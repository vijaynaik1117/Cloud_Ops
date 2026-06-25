#!/usr/bin/env python3
"""
=============================================================================
  STORAGE PERFORMANCE & IOPS ANALYSIS REPORT
=============================================================================
  Inputs:
    - IOPS-Report.xlsx   (sheets: "Complete Report", "IOPS Analysis",
                          "Throughput Analysis")
    - Storage_Report.csv

  Output:
    - storage_iops_report_<timestamp>.txt

  Calculations performed:
    - IOPS utilisation: Actual vs Max/Possible IOPS per account and SKU
    - Throughput utilisation: Actual vs Max throughput
    - Storage capacity: Used vs Allocated, utilisation %
    - Latency analysis: E2E and server latency flagging
    - Transaction throughput metrics
    - Health flags: over-utilised, high-latency, idle accounts
=============================================================================
"""

import sys
import os
import re
from datetime import datetime

try:
    import pandas as pd
    import numpy as np
    from openpyxl import load_workbook
except ImportError:
    print("Missing dependencies. Run:  pip install pandas openpyxl numpy")
    sys.exit(1)

# ---------------------------------------------------------------------------
# CONFIG — edit these to match your actual column names if they differ
# ---------------------------------------------------------------------------

IOPS_FILE   = "IOPS-Report.xlsx"
STORAGE_FILE = "Storage_Report.csv"

# Sheet names inside IOPS-Report.xlsx
SHEET_COMPLETE    = "Complete Report"
SHEET_IOPS        = "IOPS Analysis"
SHEET_THROUGHPUT  = "Throughput Analysis"

# ── Column name hints (case-insensitive substring match) ──────────────────
# If your columns are named differently, adjust these hints.

# Storage CSV columns
COL_ACCOUNT       = "storageaccountname"   # account/resource name
COL_SKU           = "sku"                  # e.g. Standard_LRS
COL_USED_GB       = "usedcapacity"         # used capacity in bytes or GB
COL_ALLOC_GB      = "allocatedcapacity"    # allocated / max capacity
COL_AVAILABILITY  = "availability"         # % 0-100 or 0-1
COL_E2E_LATENCY   = "successE2ELatencyMs"  # end-to-end latency ms
COL_SRV_LATENCY   = "successServerLatencyMs"
COL_FILE_LATENCY  = "fileSuccessServerLatencyMs"
COL_TRANSACTIONS  = "transactions"

# IOPS sheet columns
COL_EST_IOPS      = "estimatedIOPS"        # actual / observed IOPS
COL_MAX_IOPS      = "maxIOPS"              # provisioned / possible IOPS
COL_IOPS_UTIL     = "iopsUtilization"      # if pre-calculated

# Throughput sheet columns
COL_ACT_TPUT      = "actualThroughputMBps"
COL_MAX_TPUT      = "maxThroughputMBps"
COL_TPUT_UTIL     = "throughputUtilization"

# ── Thresholds ─────────────────────────────────────────────────────────────
OVER_UTIL_THRESHOLD   = 90.0   # % capacity utilisation flagged as over-used
HIGH_IOPS_THRESHOLD   = 1000   # IOPS count flagged as "high"
IOPS_UTIL_WARN        = 80.0   # IOPS utilisation % that triggers a warning
LATENCY_HIGH_MS       = 100    # E2E latency threshold (ms) for flag
FILE_LATENCY_HIGH_MS  = 500    # File-server latency threshold
AVAIL_LOW_PCT         = 99.9   # Availability below this is flagged
TOP_N                 = 20     # How many rows to show in Top-N tables

# ---------------------------------------------------------------------------
# HELPER UTILITIES
# ---------------------------------------------------------------------------

def find_col(df: pd.DataFrame, hint: str) -> str | None:
    """Return first column name whose lowered string contains the hint."""
    hint = hint.lower().replace("_", "")
    for col in df.columns:
        if hint in col.lower().replace("_", "").replace(" ", ""):
            return col
    return None


def safe_col(df: pd.DataFrame, hint: str, default=None) -> pd.Series:
    col = find_col(df, hint)
    if col:
        return pd.to_numeric(df[col], errors="coerce")
    if default is not None:
        return pd.Series([default] * len(df), index=df.index)
    return pd.Series([np.nan] * len(df), index=df.index)


def name_col(df: pd.DataFrame) -> str | None:
    """Best-guess account / resource name column."""
    for hint in ["storageaccountname", "accountname", "resourcename",
                 "name", "account"]:
        c = find_col(df, hint)
        if c:
            return c
    return df.columns[0]           # fallback: first column


def to_gb(series: pd.Series) -> pd.Series:
    """Auto-scale bytes → GB if values look like bytes (> 1e6 median)."""
    med = series.median()
    if pd.isna(med):
        return series
    if med > 1e9:
        return series / 1e9
    if med > 1e6:
        return series / 1e6
    return series                  # already GB (or MB — warn below)


def pct(num, den):
    """Safe percentage."""
    with np.errstate(divide="ignore", invalid="ignore"):
        result = np.where(den > 0, num / den * 100, np.nan)
    return result


def hr(char="─", width=72):
    return char * width


def section(title):
    bar = hr("─")
    return f"\n{bar}\n  {title}\n{bar}"


def fmt_gb(val):
    if pd.isna(val):
        return "N/A"
    return f"{val:>14,.2f} GB"


def fmt_iops(val):
    if pd.isna(val):
        return "N/A"
    return f"{int(val):>12,} IOPS"


def fmt_mbps(val):
    if pd.isna(val):
        return "N/A"
    return f"{val:>10,.2f} MB/s"


def fmt_pct(val):
    if pd.isna(val):
        return "   N/A"
    return f"{val:>6.2f}%"


# ---------------------------------------------------------------------------
# LOAD FILES
# ---------------------------------------------------------------------------

def load_storage_csv(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise FileNotFoundError(f"Storage CSV not found: {path}")
    df = pd.read_csv(path, low_memory=False)
    df.columns = [c.strip() for c in df.columns]
    print(f"  [CSV]  {path}: {len(df):,} rows × {len(df.columns)} columns")
    return df


def load_iops_xlsx(path: str) -> dict[str, pd.DataFrame]:
    if not os.path.exists(path):
        raise FileNotFoundError(f"IOPS Excel not found: {path}")
    wb = load_workbook(path, read_only=True, data_only=True)
    sheets = {}
    for sheet_name in wb.sheetnames:
        df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
        df.columns = [str(c).strip() for c in df.columns]
        sheets[sheet_name] = df
        print(f"  [XLSX] {path} → '{sheet_name}': "
              f"{len(df):,} rows × {len(df.columns)} columns")
    return sheets


# ---------------------------------------------------------------------------
# CALCULATIONS
# ---------------------------------------------------------------------------

def calc_storage_metrics(df: pd.DataFrame) -> pd.DataFrame:
    """Enrich Storage CSV with derived metrics."""
    name = name_col(df)
    df["_name"]   = df[name].astype(str).str.strip()
    df["_used_gb"]  = to_gb(safe_col(df, COL_USED_GB))
    df["_alloc_gb"] = to_gb(safe_col(df, COL_ALLOC_GB))
    df["_util_pct"] = pct(df["_used_gb"], df["_alloc_gb"])
    df["_avail"]    = safe_col(df, COL_AVAILABILITY)
    # normalise availability to 0-100
    if df["_avail"].median() <= 1.0:
        df["_avail"] = df["_avail"] * 100
    df["_e2e_ms"]   = safe_col(df, COL_E2E_LATENCY)
    df["_srv_ms"]   = safe_col(df, COL_SRV_LATENCY)
    df["_file_ms"]  = safe_col(df, COL_FILE_LATENCY)
    df["_txn"]      = safe_col(df, COL_TRANSACTIONS)
    df["_sku"]      = df[find_col(df, COL_SKU) or df.columns[1]].astype(str).str.strip() \
                      if find_col(df, COL_SKU) else "Unknown"
    return df


def calc_iops_metrics(iops_df: pd.DataFrame) -> pd.DataFrame:
    """Derive IOPS utilisation from the IOPS Analysis sheet."""
    name = name_col(iops_df)
    iops_df["_name"]     = iops_df[name].astype(str).str.strip()
    iops_df["_act_iops"] = safe_col(iops_df, COL_EST_IOPS)
    iops_df["_max_iops"] = safe_col(iops_df, COL_MAX_IOPS)

    # If a pre-calculated utilisation column exists, use it
    util_col = find_col(iops_df, COL_IOPS_UTIL)
    if util_col:
        iops_df["_iops_util"] = pd.to_numeric(iops_df[util_col], errors="coerce")
        if iops_df["_iops_util"].median() <= 1.0:
            iops_df["_iops_util"] = iops_df["_iops_util"] * 100
    else:
        iops_df["_iops_util"] = pct(iops_df["_act_iops"], iops_df["_max_iops"])

    return iops_df


def calc_throughput_metrics(tput_df: pd.DataFrame) -> pd.DataFrame:
    """Derive throughput utilisation from the Throughput Analysis sheet."""
    name = name_col(tput_df)
    tput_df["_name"]     = tput_df[name].astype(str).str.strip()
    tput_df["_act_mbps"] = safe_col(tput_df, COL_ACT_TPUT)
    tput_df["_max_mbps"] = safe_col(tput_df, COL_MAX_TPUT)

    util_col = find_col(tput_df, COL_TPUT_UTIL)
    if util_col:
        tput_df["_tput_util"] = pd.to_numeric(tput_df[util_col], errors="coerce")
        if tput_df["_tput_util"].median() <= 1.0:
            tput_df["_tput_util"] = tput_df["_tput_util"] * 100
    else:
        tput_df["_tput_util"] = pct(tput_df["_act_mbps"], tput_df["_max_mbps"])

    return tput_df


# ---------------------------------------------------------------------------
# REPORT BUILDER
# ---------------------------------------------------------------------------

def build_report(storage_df: pd.DataFrame,
                 iops_df: pd.DataFrame,
                 tput_df: pd.DataFrame,
                 complete_df: pd.DataFrame) -> str:

    lines = []
    ts = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")

    # ── Header ──────────────────────────────────────────────────────────────
    lines += [
        hr("="),
        "  STORAGE PERFORMANCE & IOPS ANALYSIS REPORT",
        hr("="),
        f"  Generated At   : {ts}",
        f"  Storage CSV    : {STORAGE_FILE}",
        f"  IOPS Report    : {IOPS_FILE}",
        "",
    ]

    # ── OVERVIEW ────────────────────────────────────────────────────────────
    total_accounts  = len(storage_df)
    total_used_gb   = storage_df["_used_gb"].sum()
    total_alloc_gb  = storage_df["_alloc_gb"].sum()
    overall_util    = total_used_gb / total_alloc_gb * 100 if total_alloc_gb > 0 else 0
    avg_avail       = storage_df["_avail"].mean()
    avg_e2e_ms      = storage_df["_e2e_ms"].mean()
    total_txn       = storage_df["_txn"].sum()
    total_act_iops  = iops_df["_act_iops"].sum()
    total_max_iops  = iops_df["_max_iops"].sum()
    overall_iops_util = total_act_iops / total_max_iops * 100 if total_max_iops > 0 else 0
    total_act_mbps  = tput_df["_act_mbps"].sum()
    total_max_mbps  = tput_df["_max_mbps"].sum()
    overall_tput_util = total_act_mbps / total_max_mbps * 100 if total_max_mbps > 0 else 0

    lines += [
        section("OVERVIEW"),
        f"  Total Storage Accounts   : {total_accounts:,}",
        f"  Total Used Capacity      : {total_used_gb:>14,.2f} GB",
        f"  Total Allocated Capacity : {total_alloc_gb:>14,.2f} GB",
        f"  Overall Storage Util     : {overall_util:>6.2f}%",
        f"  Avg Availability         : {avg_avail:.2f}%",
        f"  Avg E2E Latency          : {avg_e2e_ms:.2f} ms",
        f"  Total Transactions       : {total_txn:,.0f}",
        "",
        f"  Total Actual IOPS        : {total_act_iops:>14,.0f}",
        f"  Total Max/Possible IOPS  : {total_max_iops:>14,.0f}",
        f"  Overall IOPS Utilisation : {overall_iops_util:>6.2f}%",
        "",
        f"  Total Actual Throughput  : {total_act_mbps:>14,.2f} MB/s",
        f"  Total Max Throughput     : {total_max_mbps:>14,.2f} MB/s",
        f"  Overall Throughput Util  : {overall_tput_util:>6.2f}%",
    ]

    # ── SKU BREAKDOWN ───────────────────────────────────────────────────────
    lines.append(section("SKU / REPLICATION BREAKDOWN"))
    sku_grp = storage_df.groupby("_sku").agg(
        accounts=("_name", "count"),
        used_gb=("_used_gb", "sum"),
        alloc_gb=("_alloc_gb", "sum"),
    ).sort_values("used_gb", ascending=False)

    for sku, row in sku_grp.iterrows():
        util = row["used_gb"] / row["alloc_gb"] * 100 if row["alloc_gb"] > 0 else 0
        lines.append(
            f"  {sku:<35}  {row['accounts']:>5} accts  "
            f"Used:{fmt_gb(row['used_gb'])}  "
            f"Alloc:{fmt_gb(row['alloc_gb'])}  "
            f"Util:{fmt_pct(util)}"
        )

    # ── IOPS ANALYSIS ───────────────────────────────────────────────────────
    lines.append(section("IOPS UTILISATION SUMMARY"))
    lines += [
        f"  {'Metric':<40} {'Value':>15}",
        f"  {hr('-', 56)}",
        f"  {'Total Actual IOPS':<40} {total_act_iops:>14,.0f}",
        f"  {'Total Max/Possible IOPS':<40} {total_max_iops:>14,.0f}",
        f"  {'Remaining Headroom (IOPS)':<40} {max(0, total_max_iops - total_act_iops):>14,.0f}",
        f"  {'Overall IOPS Utilisation':<40} {overall_iops_util:>14.2f}%",
        f"  {'Accounts with IOPS data':<40} {iops_df['_act_iops'].notna().sum():>14,}",
        f"  {'Accounts at >={IOPS_UTIL_WARN}% IOPS util':<40} "
        f"{(iops_df['_iops_util'] >= IOPS_UTIL_WARN).sum():>14,}",
        f"  {'Max single-account IOPS':<40} {iops_df['_act_iops'].max():>14,.0f}",
        f"  {'Avg IOPS per account':<40} {iops_df['_act_iops'].mean():>14,.0f}",
        f"  {'Median IOPS per account':<40} {iops_df['_act_iops'].median():>14,.0f}",
    ]

    # ── IOPS UTILISATION DISTRIBUTION ───────────────────────────────────────
    lines.append(section("IOPS UTILISATION DISTRIBUTION (Actual / Max)"))
    iops_valid = iops_df.dropna(subset=["_iops_util"])
    buckets = [
        ("0–25%   (Low / Idle)",          0,  25),
        ("25–50%  (Moderate)",            25,  50),
        ("50–75%  (Normal)",              50,  75),
        ("75–90%  (High)",                75,  90),
        ("90–100% (Near Capacity ⚠)",     90, 100),
        (">100%   (Over-provisioned ‼)", 100, 999),
    ]
    for label, lo, hi in buckets:
        mask = (iops_valid["_iops_util"] >= lo) & (iops_valid["_iops_util"] < hi)
        n = mask.sum()
        bar = "█" * min(40, int(n / max(1, len(iops_valid)) * 40))
        lines.append(f"  {label:<35}  {n:>5} accounts  {bar}")

    # ── TOP N HIGH IOPS ──────────────────────────────────────────────────────
    lines.append(section(f"TOP {TOP_N} HIGH IOPS ACCOUNTS"))
    top_iops = iops_df.nlargest(TOP_N, "_act_iops")[
        ["_name", "_act_iops", "_max_iops", "_iops_util"]
    ]
    lines.append(f"  {'Account':<45} {'Actual':>10} {'Max':>10} {'Util':>8}")
    lines.append(f"  {hr('-', 75)}")
    for _, row in top_iops.iterrows():
        lines.append(
            f"  {row['_name']:<45} "
            f"{row['_act_iops']:>10,.0f} "
            f"{row['_max_iops']:>10,.0f} "
            f"{fmt_pct(row['_iops_util'])}"
        )

    # ── HIGH IOPS UTIL ACCOUNTS ──────────────────────────────────────────────
    warn_iops = iops_df[iops_df["_iops_util"] >= IOPS_UTIL_WARN].sort_values(
        "_iops_util", ascending=False
    )
    lines.append(section(
        f"ACCOUNTS AT ≥{IOPS_UTIL_WARN}% IOPS UTILISATION  ⚠  "
        f"({len(warn_iops)} accounts)"
    ))
    if len(warn_iops) == 0:
        lines.append("  None — all accounts below threshold.")
    else:
        lines.append(f"  {'Account':<45} {'Actual':>10} {'Max':>10} {'Util':>8}")
        lines.append(f"  {hr('-', 75)}")
        for _, row in warn_iops.iterrows():
            flag = "‼" if row["_iops_util"] >= 100 else "⚠"
            lines.append(
                f"  {row['_name']:<45} "
                f"{row['_act_iops']:>10,.0f} "
                f"{row['_max_iops']:>10,.0f} "
                f"{fmt_pct(row['_iops_util'])} {flag}"
            )

    # ── THROUGHPUT ANALYSIS ─────────────────────────────────────────────────
    lines.append(section("THROUGHPUT UTILISATION SUMMARY"))
    lines += [
        f"  {'Metric':<40} {'Value':>15}",
        f"  {hr('-', 56)}",
        f"  {'Total Actual Throughput':<40} {fmt_mbps(total_act_mbps)}",
        f"  {'Total Max Throughput':<40} {fmt_mbps(total_max_mbps)}",
        f"  {'Headroom':<40} {fmt_mbps(max(0, total_max_mbps - total_act_mbps))}",
        f"  {'Overall Throughput Util':<40} {overall_tput_util:>14.2f}%",
        f"  {'Max single-account Throughput':<40} {fmt_mbps(tput_df['_act_mbps'].max())}",
        f"  {'Avg Throughput per account':<40} {fmt_mbps(tput_df['_act_mbps'].mean())}",
    ]

    lines.append(section(f"TOP {TOP_N} HIGHEST THROUGHPUT ACCOUNTS"))
    top_tput = tput_df.nlargest(TOP_N, "_act_mbps")[
        ["_name", "_act_mbps", "_max_mbps", "_tput_util"]
    ]
    lines.append(f"  {'Account':<45} {'Actual MB/s':>12} {'Max MB/s':>10} {'Util':>8}")
    lines.append(f"  {hr('-', 77)}")
    for _, row in top_tput.iterrows():
        lines.append(
            f"  {row['_name']:<45} "
            f"{row['_act_mbps']:>12,.2f} "
            f"{row['_max_mbps']:>10,.2f} "
            f"{fmt_pct(row['_tput_util'])}"
        )

    # ── STORAGE CAPACITY ────────────────────────────────────────────────────
    lines.append(section(f"TOP {TOP_N} BY USED CAPACITY"))
    top_used = storage_df.nlargest(TOP_N, "_used_gb")[
        ["_name", "_used_gb", "_alloc_gb", "_util_pct"]
    ]
    lines.append(f"  {'Account':<45} {'Used GB':>15} {'Alloc GB':>15} {'Util':>8}")
    lines.append(f"  {hr('-', 85)}")
    for _, row in top_used.iterrows():
        lines.append(
            f"  {row['_name']:<45} "
            f"{fmt_gb(row['_used_gb'])} "
            f"{fmt_gb(row['_alloc_gb'])} "
            f"{fmt_pct(row['_util_pct'])}"
        )

    # ── OVER-UTILISED CAPACITY ──────────────────────────────────────────────
    over = storage_df[storage_df["_util_pct"] >= OVER_UTIL_THRESHOLD].sort_values(
        "_util_pct", ascending=False
    )
    lines.append(section(
        f"OVER-UTILISED ACCOUNTS — Capacity ≥ {OVER_UTIL_THRESHOLD}%  ⚠  "
        f"({len(over)} accounts)"
    ))
    if len(over) == 0:
        lines.append("  None — all accounts below threshold.")
    else:
        lines.append(f"  {'Account':<45} {'Used GB':>15} {'Alloc GB':>15} {'Util':>8}")
        lines.append(f"  {hr('-', 85)}")
        for _, row in over.iterrows():
            lines.append(
                f"  {row['_name']:<45} "
                f"{fmt_gb(row['_used_gb'])} "
                f"{fmt_gb(row['_alloc_gb'])} "
                f"{fmt_pct(row['_util_pct'])}"
            )

    # ── LATENCY ─────────────────────────────────────────────────────────────
    hi_lat = storage_df[storage_df["_e2e_ms"] > LATENCY_HIGH_MS].sort_values(
        "_e2e_ms", ascending=False
    )
    lines.append(section(
        f"HIGH E2E LATENCY ACCOUNTS — > {LATENCY_HIGH_MS} ms  ⚠  "
        f"({len(hi_lat)} accounts)"
    ))
    if len(hi_lat) == 0:
        lines.append(f"  None — no accounts exceed {LATENCY_HIGH_MS} ms.")
    else:
        for _, row in hi_lat.head(TOP_N).iterrows():
            lines.append(f"  {row['_name']:<50}  {row['_e2e_ms']:>8.2f} ms")

    lines.append(section(f"LOW E2E LATENCY — Bottom {TOP_N} (non-zero)"))
    low_lat = storage_df[storage_df["_e2e_ms"] > 0].nsmallest(TOP_N, "_e2e_ms")
    for _, row in low_lat.iterrows():
        lines.append(f"  {row['_name']:<50}  {row['_e2e_ms']:>8.2f} ms")

    hi_file_lat = storage_df[
        storage_df["_file_ms"].notna() & (storage_df["_file_ms"] > FILE_LATENCY_HIGH_MS)
    ].sort_values("_file_ms", ascending=False)
    lines.append(section(
        f"HIGH FILE SERVER LATENCY — > {FILE_LATENCY_HIGH_MS} ms  "
        f"({len(hi_file_lat)} accounts)"
    ))
    if len(hi_file_lat) == 0:
        lines.append("  None — no file server accounts exceed threshold.")
    else:
        for _, row in hi_file_lat.head(TOP_N).iterrows():
            lines.append(f"  {row['_name']:<50}  {row['_file_ms']:>8.2f} ms")

    # ── AVAILABILITY ────────────────────────────────────────────────────────
    low_avail = storage_df[storage_df["_avail"] < AVAIL_LOW_PCT].sort_values("_avail")
    lines.append(section(
        f"LOW AVAILABILITY ACCOUNTS — < {AVAIL_LOW_PCT}%  "
        f"({len(low_avail)} accounts)"
    ))
    if len(low_avail) == 0:
        lines.append(f"  None — all accounts at {AVAIL_LOW_PCT}%+ availability.")
    else:
        for _, row in low_avail.head(TOP_N).iterrows():
            lines.append(f"  {row['_name']:<50}  {row['_avail']:>7.2f}%")

    # ── COMBINED HEALTH SUMMARY ──────────────────────────────────────────────
    lines.append(section("COMBINED HEALTH FLAGS SUMMARY"))

    def clean_names(series):
        return {n for n in series if isinstance(n, str) and n.strip()}

    iops_warn_set  = clean_names(iops_df[iops_df["_iops_util"] >= IOPS_UTIL_WARN]["_name"])
    cap_over_set   = clean_names(over["_name"])
    hi_lat_set     = clean_names(hi_lat["_name"])
    low_avail_set  = clean_names(low_avail["_name"])
    all_flagged    = iops_warn_set | cap_over_set | hi_lat_set | low_avail_set

    lines += [
        f"  Accounts with IOPS util ≥ {IOPS_UTIL_WARN}%   : {len(iops_warn_set):>5}",
        f"  Accounts with capacity util ≥ {OVER_UTIL_THRESHOLD}%  : {len(cap_over_set):>5}",
        f"  Accounts with high latency (> {LATENCY_HIGH_MS} ms) : {len(hi_lat_set):>5}",
        f"  Accounts with low availability       : {len(low_avail_set):>5}",
        f"  {hr('-', 50)}",
        f"  Total accounts with ≥1 flag          : {len(all_flagged):>5}",
        f"  Accounts with multiple flags         : "
        f"{len(iops_warn_set & cap_over_set | iops_warn_set & hi_lat_set | cap_over_set & hi_lat_set):>5}",
    ]

    # Strip any NaN/float values that crept in from empty name cells
    all_flagged = {n for n in all_flagged if isinstance(n, str) and n.strip()}

    multi_flag = []
    for name in sorted(all_flagged):
        flags = []
        if name in iops_warn_set:      flags.append("HIGH_IOPS_UTIL")
        if name in cap_over_set:       flags.append("OVER_CAPACITY")
        if name in hi_lat_set:         flags.append("HIGH_LATENCY")
        if name in low_avail_set:      flags.append("LOW_AVAIL")
        if len(flags) > 1:
            multi_flag.append((name, flags))

    if multi_flag:
        lines.append("")
        lines.append("  Accounts with MULTIPLE flags (action required):")
        lines.append(f"  {'Account':<45}  Flags")
        lines.append(f"  {hr('-', 70)}")
        for name, flags in sorted(multi_flag):
            lines.append(f"  {name:<45}  {', '.join(flags)}")

    # ── TRANSACTION BREAKDOWN ───────────────────────────────────────────────
    lines.append(section("TRANSACTION METRICS"))
    lines += [
        f"  Total Transactions          : {storage_df['_txn'].sum():>18,.0f}",
        f"  Max Transactions (account)  : {storage_df['_txn'].max():>18,.0f}",
        f"  Avg Transactions (account)  : {storage_df['_txn'].mean():>18,.0f}",
        f"  Accounts with 0 transactions: "
        f"{(storage_df['_txn'].fillna(0) == 0).sum():>5}  "
        "← candidates for decommission",
    ]

    top_txn = storage_df.nlargest(TOP_N, "_txn")[["_name", "_txn", "_sku"]]
    lines.append(f"\n  Top {TOP_N} by Transactions:")
    lines.append(f"  {'Account':<45} {'Transactions':>15}  SKU")
    lines.append(f"  {hr('-', 75)}")
    for _, row in top_txn.iterrows():
        lines.append(
            f"  {row['_name']:<45} {row['_txn']:>15,.0f}  {row['_sku']}"
        )

    # ── FOOTER ──────────────────────────────────────────────────────────────
    lines += [
        "",
        hr("="),
        f"  Sources : {IOPS_FILE}  |  {STORAGE_FILE}",
        f"  Report generated at {ts}",
        hr("="),
    ]

    return "\n".join(lines)


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    print("\n" + "=" * 60)
    print("  STORAGE & IOPS REPORT — loading files …")
    print("=" * 60)

    # ── Load ─────────────────────────────────────────────────────────────
    storage_df = load_storage_csv(STORAGE_FILE)
    sheets     = load_iops_xlsx(IOPS_FILE)

    # ── Identify sheets (flexible matching) ─────────────────────────────
    def pick_sheet(sheets, hint):
        hint_lower = hint.lower()
        for k in sheets:
            if hint_lower in k.lower():
                return k, sheets[k]
        # fallback: first sheet
        first = list(sheets.items())[0]
        print(f"  [WARN] Sheet matching '{hint}' not found; using '{first[0]}'")
        return first

    _, complete_df  = pick_sheet(sheets, "complete")
    _, iops_raw     = pick_sheet(sheets, "iops")
    _, tput_raw     = pick_sheet(sheets, "throughput")

    # ── Enrich ───────────────────────────────────────────────────────────
    print("\n  Computing metrics …")
    storage_df  = calc_storage_metrics(storage_df)
    iops_df     = calc_iops_metrics(iops_raw.copy())
    tput_df     = calc_throughput_metrics(tput_raw.copy())

    # ── Build report ─────────────────────────────────────────────────────
    print("  Building report …")
    report = build_report(storage_df, iops_df, tput_df, complete_df)

    # ── Write output ─────────────────────────────────────────────────────
    ts_file = datetime.utcnow().strftime("%Y%m%d_%H%M%S")
    out_path = f"storage_iops_report_{ts_file}.txt"
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(report)

    print(f"\n  ✅  Report written → {out_path}")
    print(report[:3000])   # preview first 3000 chars in terminal


if __name__ == "__main__":
    main()
