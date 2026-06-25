#!/usr/bin/env python3
"""
=============================================================================
  AZURE STORAGE PERFORMANCE & IOPS ANALYSIS REPORT
=============================================================================
  Input  : IOPS-Report.xlsx  (sheet "📄 Full Data" + summary sheets)
  Output : storage_iops_report_<timestamp>.txt

  Usage  : python storage_iops_report.py [path/to/IOPS-Report.xlsx]
=============================================================================
"""

import sys
import os
from datetime import datetime

try:
    import pandas as pd
    import numpy as np
    from openpyxl import load_workbook
except ImportError:
    print("Missing dependencies.  Run:  pip install pandas openpyxl numpy")
    sys.exit(1)

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────
IOPS_FILE   = "IOPS-Report.xlsx"          # override via CLI arg
FULL_SHEET  = "Full Data"   # keyword match — emoji handled automatically

TOP_N                = 20
IOPS_HIGH_THRESH     = 1_000             # IOPS flagged as "High"
IOPS_WARN_THRESH     = 750              # IOPS flagged as "Warning"
IOPS_UTIL_CRITICAL   = 80.0            # IOPS util % → Critical
IOPS_UTIL_WARN       = 50.0            # IOPS util % → Warning
TPUT_UTIL_WARN       = 80.0            # Throughput util % → Warning
LATENCY_HIGH_MS      = 100             # E2E latency flag (ms)
LATENCY_CRITICAL_MS  = 500             # E2E latency critical (ms)
AVAIL_LOW_PCT        = 99.9            # Availability flag threshold

# ─────────────────────────────────────────────────────────────────────────────
# FORMATTING HELPERS
# ─────────────────────────────────────────────────────────────────────────────
W = 76   # report width

def hr(char="─", w=W):   return char * w
def sec(title):          return f"\n{hr()}\n  {title}\n{hr()}"

def fgb(v):
    if pd.isna(v): return "       N/A"
    return f"{v:>12,.2f} GB"

def fiops(v):
    if pd.isna(v): return "       N/A"
    return f"{int(v):>12,} IOPS"

def fmbps(v):
    if pd.isna(v): return "      N/A"
    return f"{v:>10,.2f} MB/s"

def fpct(v):
    if pd.isna(v): return "    N/A"
    return f"{v:>6.2f}%"

def fms(v):
    if pd.isna(v): return "    N/A"
    return f"{v:>7.2f} ms"

def fnum(v):
    if pd.isna(v): return "        N/A"
    return f"{v:>14,.0f}"

def bar_chart(val, max_val, width=30, char="█"):
    if max_val == 0 or pd.isna(val): return " " * width
    filled = int(min(val / max_val, 1.0) * width)
    return char * filled + "░" * (width - filled)

def health_icon(h):
    icons = {"Critical": "🔴", "Warning": "🟡", "Healthy": "🟢",
             "Unknown": "⚪", "Idle": "💤"}
    return icons.get(str(h), "⚪")

def clean_sku(s):
    return str(s).replace("SkuName.", "").replace("_", " ").title()

def clean_kind(k):
    return str(k).replace("Kind.", "").replace("_", " ").title()

# ─────────────────────────────────────────────────────────────────────────────
# LOAD & ENRICH
# ─────────────────────────────────────────────────────────────────────────────
def find_sheet(path, keyword):
    """
    Find the best sheet to use as the full data source:
      1. Match by keyword substring (strips emojis/spaces, case-insensitive)
      2. If no keyword match, pick the sheet with the MOST columns
         (full-data sheets are almost always the widest)
    Returns the sheet index.
    """
    from openpyxl import load_workbook as _lw
    import re
    wb = _lw(path, read_only=True, data_only=True)
    names = wb.sheetnames

    kw = re.sub(r"[^a-z0-9]", "", keyword.lower())
    for i, name in enumerate(names):
        clean = re.sub(r"[^a-z0-9]", "", name.lower())
        if kw in clean:
            print(f"  Sheet matched  : '{name}'  (index {i})")
            wb.close()
            return i

    # No keyword match → find the widest sheet (most columns = full data)
    best_idx, best_cols = 0, 0
    for i, name in enumerate(names):
        ws = wb[name]
        # count non-empty cells in first row = column count
        ncols = sum(1 for c in next(ws.iter_rows(max_row=1), []) if c.value is not None)
        if ncols > best_cols:
            best_cols, best_idx = ncols, i

    print(f"  Sheet fallback : '{names[best_idx]}'  (index {best_idx}, {best_cols} columns)")
    wb.close()
    return best_idx


def load_data(path):
    if not os.path.exists(path):
        raise FileNotFoundError(f"File not found: {path}")
    print(f"  Loading: {path}")
    sheet_idx = find_sheet(path, FULL_SHEET)
    df = pd.read_excel(path, sheet_name=sheet_idx, engine="openpyxl")
    print(f"  Rows: {len(df):,}  |  Columns: {len(df.columns)}")
    return df

def enrich(df):
    """Add derived/normalised columns."""
    # Coerce every column that looks numeric — safe regardless of which columns exist
    for c in df.columns:
        if df[c].dtype == object:
            converted = pd.to_numeric(df[c], errors="coerce")
            # Only replace if at least some values converted (avoids clobbering text cols)
            if converted.notna().sum() > df[c].notna().sum() * 0.1:
                df[c] = converted

    # Ensure required helper columns always exist (NaN if source col missing)
    _ensure_cols = {
        "UsedCapacityGB":                 ["UsedCapacityGB","usedCapacity","used_capacity_gb"],
        "Actual_TotalTransactions":       ["Actual_TotalTransactions","transactions","Transactions"],
        "Actual_AvgIngressMBps":          ["Actual_AvgIngressMBps","ingress","ingressMBps"],
        "Actual_AvgEgressMBps":           ["Actual_AvgEgressMBps","egress","egressMBps"],
        "Actual_PeakIngressMBps":         ["Actual_PeakIngressMBps","peakIngress"],
        "Actual_PeakEgressMBps":          ["Actual_PeakEgressMBps","peakEgress"],
        "Actual_TotalIngressGB":          ["Actual_TotalIngressGB","totalIngress"],
        "Actual_TotalEgressGB":           ["Actual_TotalEgressGB","totalEgress"],
        "Actual_PeakIOPS":                ["Actual_PeakIOPS","peakIOPS","PeakIOPS"],
        "Latency_AvgE2EMS":               ["Latency_AvgE2EMS","successE2ELatencyMs","e2eLatency"],
        "Latency_MaxE2EMS":               ["Latency_MaxE2EMS","maxE2ELatency"],
        "Latency_MinE2EMS":               ["Latency_MinE2EMS","minE2ELatency"],
        "Latency_AvgServerMS":            ["Latency_AvgServerMS","successServerLatencyMs","serverLatency"],
        "Latency_MaxServerMS":            ["Latency_MaxServerMS","maxServerLatency"],
        "Latency_NetworkMS":              ["Latency_NetworkMS","networkLatency"],
    }
    for canonical, candidates in _ensure_cols.items():
        if canonical not in df.columns:
            for alt in candidates:
                if alt in df.columns:
                    df[canonical] = pd.to_numeric(df[alt], errors="coerce")
                    break
            else:
                df[canonical] = np.nan  # column missing entirely — fill with NaN

    def gcol(df, *names):
        """Return first matching column as numeric Series, or NaN Series if none found."""
        for n in names:
            if n in df.columns:
                return pd.to_numeric(df[n], errors="coerce")
        return pd.Series([np.nan] * len(df), index=df.index)

    # Best IOPS figure: Estimated → Actual_AvgIOPS → Actual_PeakIOPS → 0
    df["_iops"]     = gcol(df, "EstimatedIOPS", "Actual_AvgIOPS", "Actual_PeakIOPS")
    df["_max_iops"] = gcol(df, "SKU_MaxIOPS", "MaxIOPS")
    df["_tput"]     = gcol(df, "EstimatedThroughputMBps", "Actual_AvgEgressMBps", "ActualThroughputMBps")
    df["_max_tput"] = gcol(df, "SKU_MaxThroughputMBps", "MaxThroughputMBps")

    # IOPS util: use pre-calculated if present, else derive
    _iops_util_raw = gcol(df, "IOPS_Utilization_Percent", "iopsUtilization", "IOPSUtilization")
    if _iops_util_raw.notna().any():
        df["_iops_util"] = np.where(_iops_util_raw <= 1.0,
                                    _iops_util_raw * 100, _iops_util_raw)
    else:
        df["_iops_util"] = np.where(
            df["_max_iops"] > 0,
            df["_iops"] / df["_max_iops"] * 100,
            np.nan)

    # Throughput util
    _tput_util_raw = gcol(df, "Throughput_Utilization_Percent", "throughputUtilization")
    if _tput_util_raw.notna().any():
        df["_tput_util"] = np.where(_tput_util_raw <= 1.0,
                                    _tput_util_raw * 100, _tput_util_raw)
    else:
        df["_tput_util"] = np.where(
            df["_max_tput"] > 0,
            df["_tput"] / df["_max_tput"] * 100,
            np.nan)

    # Classify health based on data where Performance_Health is unknown
    def classify(row):
        h = str(row["Performance_Health"]).strip() if "Performance_Health" in row.index else ""
        if h in ("Critical", "Warning", "Healthy", "Idle"):
            return h
        iops = row["_iops_util"] if "_iops_util" in row.index else np.nan
        if pd.isna(iops):
            return "Unknown"
        if iops >= IOPS_UTIL_CRITICAL:
            return "Critical"
        if iops >= IOPS_UTIL_WARN:
            return "Warning"
        txn = row["Actual_TotalTransactions"] if "Actual_TotalTransactions" in row.index else 1
        if pd.notna(txn) and txn == 0:
            return "Idle"
        return "Healthy"

    df["_health"] = df.apply(classify, axis=1)

    def safe_str_col(df, *names, transform=None, default="Unknown"):
        for n in names:
            if n in df.columns:
                s = df[n].fillna(default).astype(str).str.strip()
                return s.apply(transform) if transform else s
        return pd.Series([default] * len(df), index=df.index)

    # Clean display columns — tries multiple possible column names
    df["_sku"]      = safe_str_col(df, "SKU", "sku", "SKU_Name",    transform=clean_sku)
    df["_kind"]     = safe_str_col(df, "Kind", "kind", "AccountKind", transform=clean_kind)
    df["_name"]     = safe_str_col(df, "StorageAccount", "storageAccountName",
                                       "accountName", "name", "ResourceName")
    df["_location"] = safe_str_col(df, "Location", "location", "Region")
    df["_rg"]       = safe_str_col(df, "ResourceGroup", "resourceGroup", "resource_group")
    df["_sub"]      = safe_str_col(df, "Subscription", "subscription", "SubscriptionName")

    return df

# ─────────────────────────────────────────────────────────────────────────────
# REPORT SECTIONS
# ─────────────────────────────────────────────────────────────────────────────

def s_overview(df, ts, path):
    total       = len(df)
    used_gb     = df["UsedCapacityGB"].sum()
    max_iops    = df["_max_iops"].sum()
    act_iops    = df["_iops"].sum()
    iops_head   = max(0, max_iops - act_iops)
    iops_util   = act_iops / max_iops * 100 if max_iops > 0 else 0
    act_tput    = df["_tput"].sum()
    max_tput    = df["_max_tput"].sum()
    tput_util   = act_tput / max_tput * 100 if max_tput > 0 else 0
    avg_e2e     = df["Latency_AvgE2EMS"].mean()
    avg_srv     = df["Latency_AvgServerMS"].mean()
    total_txn   = df["Actual_TotalTransactions"].sum()
    total_ing   = df["Actual_TotalIngressGB"].sum()
    total_eg    = df["Actual_TotalEgressGB"].sum()
    n_critical  = (df["_health"] == "Critical").sum()
    n_warn      = (df["_health"] == "Warning").sum()
    n_healthy   = (df["_health"] == "Healthy").sum()
    n_unknown   = (df["_health"] == "Unknown").sum()
    n_idle      = (df["_health"] == "Idle").sum()
    n_subs      = df["Subscription"].nunique()
    n_rgs       = df["ResourceGroup"].nunique()
    n_locs      = df["Location"].nunique()

    lines = [
        hr("="),
        "  AZURE STORAGE PERFORMANCE & IOPS ANALYSIS REPORT",
        hr("="),
        f"  Generated At             : {ts}",
        f"  Source File              : {path}",
        f"  Metrics Window           : Last 24 hours",
        "",
        sec("OVERVIEW"),
        f"  Total Storage Accounts   : {total:,}",
        f"  Subscriptions            : {n_subs:,}",
        f"  Resource Groups          : {n_rgs:,}",
        f"  Locations / Regions      : {n_locs:,}",
        f"  Total Used Capacity      : {fgb(used_gb)}",
        f"  Total Transactions       : {fnum(total_txn)}",
        f"  Total Ingress            : {fgb(total_ing)}",
        f"  Total Egress             : {fgb(total_eg)}",
        f"  Avg E2E Latency          : {fms(avg_e2e)}",
        f"  Avg Server Latency       : {fms(avg_srv)}",
        "",
        "  ── IOPS ──────────────────────────────────────────────",
        f"  Total Possible IOPS      : {fiops(max_iops)}",
        f"  Total Actual IOPS        : {fiops(act_iops)}",
        f"  IOPS Headroom (unused)   : {fiops(iops_head)}",
        f"  Overall IOPS Utilisation : {fpct(iops_util)}",
        "",
        "  ── THROUGHPUT ────────────────────────────────────────",
        f"  Total Max Throughput     : {fmbps(max_tput)}",
        f"  Total Actual Throughput  : {fmbps(act_tput)}",
        f"  Overall Throughput Util  : {fpct(tput_util)}",
        "",
        "  ── HEALTH DISTRIBUTION ───────────────────────────────",
        f"  🔴 Critical              : {n_critical:>5,}  accounts",
        f"  🟡 Warning               : {n_warn:>5,}  accounts",
        f"  🟢 Healthy               : {n_healthy:>5,}  accounts",
        f"  ⚪ Unknown               : {n_unknown:>5,}  accounts",
        f"  💤 Idle / No Traffic     : {n_idle:>5,}  accounts",
    ]
    return lines


def s_sku_breakdown(df):
    lines = [sec("SKU / REPLICATION BREAKDOWN")]
    grp = df.groupby("_sku").agg(
        Accounts=("_name","count"),
        Used_GB=("UsedCapacityGB","sum"),
        Act_IOPS=("_iops","sum"),
        Max_IOPS=("_max_iops","sum"),
    ).sort_values("Act_IOPS", ascending=False)

    hdr = f"  {'SKU':<28} {'Accts':>6}  {'Used GB':>12}  {'Actual IOPS':>12}  {'Max IOPS':>12}  {'IOPS Util':>9}"
    lines += [hdr, "  " + hr("-", W-2)]
    for sku, r in grp.iterrows():
        util = r.Act_IOPS / r.Max_IOPS * 100 if r.Max_IOPS > 0 else 0
        lines.append(
            f"  {sku:<28} {r.Accounts:>6,}  {fgb(r.Used_GB)}  "
            f"{fiops(r.Act_IOPS)}  {fiops(r.Max_IOPS)}  {fpct(util)}"
        )
    return lines


def s_location_breakdown(df):
    lines = [sec("LOCATION / REGION BREAKDOWN")]
    grp = df.groupby("_location").agg(
        Accounts=("_name","count"),
        Used_GB=("UsedCapacityGB","sum"),
        Act_IOPS=("_iops","sum"),
        Ingress=("Actual_TotalIngressGB","sum"),
        Egress=("Actual_TotalEgressGB","sum"),
    ).sort_values("Act_IOPS", ascending=False)

    hdr = f"  {'Location':<24} {'Accts':>6}  {'Used GB':>12}  {'IOPS':>10}  {'Ingress GB':>11}  {'Egress GB':>10}"
    lines += [hdr, "  " + hr("-", W-2)]
    for loc, r in grp.iterrows():
        lines.append(
            f"  {loc:<24} {r.Accounts:>6,}  {fgb(r.Used_GB)}  "
            f"{fiops(r.Act_IOPS)}  {fgb(r.Ingress)}  {fgb(r.Egress)}"
        )
    return lines


def s_iops_analysis(df):
    valid  = df.dropna(subset=["_iops"])
    total_act  = valid["_iops"].sum()
    total_max  = valid["_max_iops"].sum()
    total_head = max(0, total_max - total_act)
    overall    = total_act / total_max * 100 if total_max > 0 else 0

    lines = [sec("IOPS ANALYSIS — POSSIBLE vs ACTUAL")]
    lines += [
        f"  {'Metric':<42} {'Value':>16}",
        "  " + hr("-", 60),
        f"  {'Total Possible IOPS (SKU cap × accounts)':<42} {fiops(total_max)}",
        f"  {'Total Actual IOPS (Estimated)':<42} {fiops(total_act)}",
        f"  {'IOPS Headroom Remaining':<42} {fiops(total_head)}",
        f"  {'Overall Fleet IOPS Utilisation':<42} {fpct(overall)}",
        f"  {'Accounts with IOPS data':<42} {len(valid):>16,}",
        f"  {'Accounts with IOPS ≥ {0} (High)'.format(IOPS_HIGH_THRESH):<42} {(valid['_iops'] >= IOPS_HIGH_THRESH).sum():>16,}",
        f"  {'Accounts with IOPS ≥ {0} (Warning)'.format(IOPS_WARN_THRESH):<42} {(valid['_iops'] >= IOPS_WARN_THRESH).sum():>16,}",
        f"  {'Max IOPS — single account':<42} {fiops(valid['_iops'].max())}",
        f"  {'Avg IOPS — per account':<42} {fiops(valid['_iops'].mean())}",
        f"  {'Median IOPS — per account':<42} {fiops(valid['_iops'].median())}",
        f"  {'Peak IOPS observed (Actual_PeakIOPS)':<42} {fiops(df['Actual_PeakIOPS'].max())}",
        "",
        "  ── IOPS UTILISATION DISTRIBUTION ────────────────────────",
    ]

    util_valid = df.dropna(subset=["_iops_util"])
    buckets = [
        ("0 – 10%    Idle / Under-used",     0,  10),
        ("10 – 25%   Low",                  10,  25),
        ("25 – 50%   Moderate",             25,  50),
        ("50 – 80%   Normal",               50,  80),
        ("80 – 95%   High ⚠",              80,  95),
        ("95 – 100%  Near Capacity 🔴",    95, 100),
        ("> 100%     Over-provisioned ‼", 100, 999),
    ]
    total_valid = len(util_valid)
    for label, lo, hi in buckets:
        mask = (util_valid["_iops_util"] >= lo) & (util_valid["_iops_util"] < hi)
        n = mask.sum()
        pct_of_fleet = n / total_valid * 100 if total_valid > 0 else 0
        b = bar_chart(n, total_valid, width=28)
        lines.append(f"  {label:<32}  {n:>5,}  {b}  {pct_of_fleet:>5.1f}%")
    return lines


def s_top_iops(df):
    lines = [sec(f"TOP {TOP_N} HIGH IOPS ACCOUNTS")]
    top = df.nlargest(TOP_N, "_iops")
    hdr = (f"  {'#':>3}  {'Account':<40} {'SKU':<20} "
           f"{'Location':<16} {'Actual':>10} {'Max':>10} {'Util':>8}  Health")
    lines += [hdr, "  " + hr("-", W+10)]
    for i, (_, r) in enumerate(top.iterrows(), 1):
        icon = health_icon(r["_health"])
        lines.append(
            f"  {i:>3}.  {r['_name']:<40} {r['_sku']:<20} "
            f"{r['_location']:<16} {fiops(r['_iops'])} {fiops(r['_max_iops'])} "
            f"{fpct(r['_iops_util'])}  {icon} {r['_health']}"
        )
    return lines


def s_iops_critical(df):
    crit = df[df["_health"].isin(["Critical","Warning"])].sort_values("_iops", ascending=False)
    lines = [sec(f"⚠  CRITICAL / WARNING IOPS ACCOUNTS  ({len(crit)} accounts)")]
    if len(crit) == 0:
        lines.append("  ✅  None — all accounts within healthy IOPS range.")
        return lines
    hdr = (f"  {'Account':<42} {'SKU':<20} {'Actual IOPS':>12} "
           f"{'Max IOPS':>10} {'Util%':>7}  Status")
    lines += [hdr, "  " + hr("-", W+10)]
    for _, r in crit.iterrows():
        icon = health_icon(r["_health"])
        lines.append(
            f"  {r['_name']:<42} {r['_sku']:<20} {fiops(r['_iops'])} "
            f"{fiops(r['_max_iops'])} {fpct(r['_iops_util'])}  {icon} {r['_health']}"
        )
    return lines


def s_throughput(df):
    valid = df.dropna(subset=["_tput"])
    total_act = valid["_tput"].sum()
    total_max = valid["_max_tput"].sum()
    overall   = total_act / total_max * 100 if total_max > 0 else 0

    lines = [sec("THROUGHPUT ANALYSIS — POSSIBLE vs ACTUAL")]
    lines += [
        f"  {'Metric':<42} {'Value':>16}",
        "  " + hr("-", 60),
        f"  {'Total Possible Throughput':<42} {fmbps(total_max)}",
        f"  {'Total Actual Throughput':<42} {fmbps(total_act)}",
        f"  {'Overall Throughput Utilisation':<42} {fpct(overall)}",
        f"  {'Max Throughput — single account':<42} {fmbps(valid['_tput'].max())}",
        f"  {'Avg Throughput — per account':<42} {fmbps(valid['_tput'].mean())}",
        f"  {'Peak Ingress observed':<42} {fmbps(df['Actual_PeakIngressMBps'].max())}",
        f"  {'Peak Egress observed':<42} {fmbps(df['Actual_PeakEgressMBps'].max())}",
    ]

    lines.append(f"\n  Top {TOP_N} by Actual Throughput:")
    top = df.nlargest(TOP_N, "_tput")
    hdr = f"  {'Account':<42} {'SKU':<20} {'Actual MB/s':>12} {'Max MB/s':>10} {'Util':>8}"
    lines += [hdr, "  " + hr("-", W+6)]
    for _, r in top.iterrows():
        lines.append(
            f"  {r['_name']:<42} {r['_sku']:<20} {fmbps(r['_tput'])} "
            f"{fmbps(r['_max_tput'])} {fpct(r['_tput_util'])}"
        )
    return lines


def s_capacity(df):
    valid = df.dropna(subset=["UsedCapacityGB"])
    total_used = valid["UsedCapacityGB"].sum()
    total_max_iops_cap = valid["_max_iops"].sum()

    lines = [sec("STORAGE CAPACITY")]
    lines += [
        f"  Total Used Capacity      : {fgb(total_used)}",
        f"  Max single account used  : {fgb(valid['UsedCapacityGB'].max())}",
        f"  Avg used per account     : {fgb(valid['UsedCapacityGB'].mean())}",
        f"  Accounts with usage data : {len(valid):,}",
        f"  Accounts with 0 GB used  : {(valid['UsedCapacityGB'] == 0).sum():,}",
    ]

    lines.append(f"\n  Top {TOP_N} by Used Capacity:")
    top = df.nlargest(TOP_N, "UsedCapacityGB")
    hdr = (f"  {'Account':<42} {'SKU':<20} {'Location':<16} "
           f"{'Used GB':>12}  {'Kind'}")
    lines += [hdr, "  " + hr("-", W+14)]
    for _, r in top.iterrows():
        lines.append(
            f"  {r['_name']:<42} {r['_sku']:<20} {r['_location']:<16} "
            f"{fgb(r['UsedCapacityGB'])}  {r['_kind']}"
        )
    return lines


def s_latency(df):
    e2e = df.dropna(subset=["Latency_AvgE2EMS"])
    srv = df.dropna(subset=["Latency_AvgServerMS"])

    hi_crit = e2e[e2e["Latency_AvgE2EMS"] > LATENCY_CRITICAL_MS].sort_values("Latency_AvgE2EMS", ascending=False)
    hi_warn = e2e[(e2e["Latency_AvgE2EMS"] > LATENCY_HIGH_MS) & (e2e["Latency_AvgE2EMS"] <= LATENCY_CRITICAL_MS)].sort_values("Latency_AvgE2EMS", ascending=False)

    lines = [sec("LATENCY ANALYSIS")]
    lines += [
        f"  {'Metric':<42} {'Value':>16}",
        "  " + hr("-", 60),
        f"  {'Avg E2E Latency (fleet)':<42} {fms(e2e['Latency_AvgE2EMS'].mean())}",
        f"  {'Max E2E Latency (worst account)':<42} {fms(e2e['Latency_MaxE2EMS'].max())}",
        f"  {'Min E2E Latency (best account)':<42} {fms(e2e['Latency_MinE2EMS'].min())}",
        f"  {'Avg Server Latency (fleet)':<42} {fms(srv['Latency_AvgServerMS'].mean())}",
        f"  {'Avg Network Latency':<42} {fms(df['Latency_NetworkMS'].mean())}",
        f"  {'Accounts with E2E > {0} ms (critical)'.format(LATENCY_CRITICAL_MS):<42} {len(hi_crit):>16,}",
        f"  {'Accounts with E2E > {0} ms (warn)'.format(LATENCY_HIGH_MS):<42} {len(hi_warn):>16,}",
    ]

    if len(hi_crit) > 0:
        lines += ["", f"  🔴 CRITICAL E2E LATENCY (> {LATENCY_CRITICAL_MS} ms):"]
        lines.append(f"  {'Account':<44} {'Avg E2E':>10}  {'Max E2E':>10}  {'Min E2E':>10}")
        lines.append("  " + hr("-", 76))
        for _, r in hi_crit.head(TOP_N).iterrows():
            lines.append(f"  {r['_name']:<44} {fms(r['Latency_AvgE2EMS'])}  "
                         f"{fms(r['Latency_MaxE2EMS'])}  {fms(r['Latency_MinE2EMS'])}")

    if len(hi_warn) > 0:
        lines += ["", f"  🟡 HIGH E2E LATENCY ({LATENCY_HIGH_MS}–{LATENCY_CRITICAL_MS} ms):"]
        lines.append(f"  {'Account':<44} {'Avg E2E':>10}  {'Max E2E':>10}  {'Min E2E':>10}")
        lines.append("  " + hr("-", 76))
        for _, r in hi_warn.head(TOP_N).iterrows():
            lines.append(f"  {r['_name']:<44} {fms(r['Latency_AvgE2EMS'])}  "
                         f"{fms(r['Latency_MaxE2EMS'])}  {fms(r['Latency_MinE2EMS'])}")

    lines += ["", f"  🟢 TOP {TOP_N} LOWEST E2E LATENCY (best performers):"]
    low = e2e[e2e["Latency_AvgE2EMS"] > 0].nsmallest(TOP_N, "Latency_AvgE2EMS")
    lines.append(f"  {'Account':<44} {'Avg E2E':>10}  {'Server':>10}  {'Network':>10}")
    lines.append("  " + hr("-", 76))
    for _, r in low.iterrows():
        lines.append(f"  {r['_name']:<44} {fms(r['Latency_AvgE2EMS'])}  "
                     f"{fms(r['Latency_AvgServerMS'])}  {fms(r['Latency_NetworkMS'])}")
    return lines


def s_transactions(df):
    txn = df.dropna(subset=["Actual_TotalTransactions"])
    lines = [sec("TRANSACTION & TRAFFIC ANALYSIS")]
    lines += [
        f"  {'Metric':<42} {'Value':>16}",
        "  " + hr("-", 60),
        f"  {'Total Transactions (fleet)':<42} {fnum(txn['Actual_TotalTransactions'].sum())}",
        f"  {'Max Transactions — single account':<42} {fnum(txn['Actual_TotalTransactions'].max())}",
        f"  {'Avg Transactions — per account':<42} {fnum(txn['Actual_TotalTransactions'].mean())}",
        f"  {'Total Ingress (fleet)':<42} {fgb(df['Actual_TotalIngressGB'].sum())}",
        f"  {'Total Egress (fleet)':<42} {fgb(df['Actual_TotalEgressGB'].sum())}",
        f"  {'Peak Ingress — single account':<42} {fmbps(df['Actual_PeakIngressMBps'].max())}",
        f"  {'Peak Egress — single account':<42} {fmbps(df['Actual_PeakEgressMBps'].max())}",
        f"  {'Accounts with 0 transactions':<42} {(txn['Actual_TotalTransactions'] == 0).sum():>16,}  ← decommission candidates",
    ]

    lines.append(f"\n  Top {TOP_N} by Total Transactions:")
    top = df.nlargest(TOP_N, "Actual_TotalTransactions")
    hdr = f"  {'Account':<42} {'SKU':<20} {'Location':<16} {'Transactions':>14}"
    lines += [hdr, "  " + hr("-", W+10)]
    for _, r in top.iterrows():
        lines.append(f"  {r['_name']:<42} {r['_sku']:<20} {r['_location']:<16} "
                     f"{fnum(r['Actual_TotalTransactions'])}")
    return lines


def s_security(df):
    lines = [sec("🔒 SECURITY FLAGS (HTTPS / Access Policy Issues)")]
    # Security sheet accounts — we flag them from full data
    # Proxy: accounts with Unknown health and no capacity data
    flagged = df[
        (df["UsedCapacityGB"].isna() | (df["UsedCapacityGB"] == 0)) &
        (df["_health"] == "Unknown")
    ].sort_values("_name")

    lines += [
        f"  Accounts flagged for security review : {len(flagged):,}",
        f"  (Criteria: 0/null capacity + Unknown performance health)",
        "",
        f"  {'Account':<44} {'SKU':<24} {'Subscription'}",
        "  " + hr("-", W+10),
    ]
    for _, r in flagged.head(TOP_N).iterrows():
        lines.append(f"  {r['_name']:<44} {r['_sku']:<24} {r['_sub']}")
    if len(flagged) > TOP_N:
        lines.append(f"  … and {len(flagged) - TOP_N} more accounts")
    return lines


def s_idle(df):
    idle = df[
        (df["Actual_TotalTransactions"].fillna(0) == 0) |
        (df["_health"] == "Idle")
    ].sort_values("_name")
    lines = [sec(f"💤 IDLE ACCOUNTS — No Traffic Detected  ({len(idle)} accounts)")]
    if len(idle) == 0:
        lines.append("  ✅  No idle accounts detected.")
        return lines
    lines += [
        f"  {'Account':<44} {'SKU':<24} {'Used GB':>12}  {'Location'}",
        "  " + hr("-", W+10),
    ]
    for _, r in idle.head(TOP_N).iterrows():
        lines.append(f"  {r['_name']:<44} {r['_sku']:<24} "
                     f"{fgb(r['UsedCapacityGB'])}  {r['_location']}")
    if len(idle) > TOP_N:
        lines.append(f"  … and {len(idle) - TOP_N} more accounts")
    return lines


def s_recommendations(df):
    lines = [sec("📋 RECOMMENDATIONS SUMMARY")]

    rec_counts = df["Recommendation"].value_counts()
    lines += [
        f"  {'Recommendation':<60} {'Count':>6}",
        "  " + hr("-", 68),
    ]
    for rec, cnt in rec_counts.items():
        lines.append(f"  {str(rec):<60} {cnt:>6,}")

    lines += ["", "  ── ACTION REQUIRED ─────────────────────────────────────"]
    crit = df[df["_health"] == "Critical"]
    warn = df[df["_health"] == "Warning"]

    if len(crit) > 0:
        lines += [f"", f"  🔴 CRITICAL ({len(crit)}) — Immediate action needed:"]
        for _, r in crit.iterrows():
            lines.append(f"    • {r['_name']}  [{r['_sku']}]  IOPS: {fiops(r['_iops'])}  Util: {fpct(r['_iops_util'])}")
    if len(warn) > 0:
        lines += [f"", f"  🟡 WARNING ({len(warn)}) — Monitor closely:"]
        for _, r in warn.head(TOP_N).iterrows():
            lines.append(f"    • {r['_name']}  [{r['_sku']}]  IOPS: {fiops(r['_iops'])}  Util: {fpct(r['_iops_util'])}")

    # General best practices
    n_idle     = (df["Actual_TotalTransactions"].fillna(0) == 0).sum()
    n_sec      = ((df["UsedCapacityGB"].fillna(0) == 0) & (df["_health"] == "Unknown")).sum()

    lines += [
        "",
        "  ── GENERAL RECOMMENDATIONS ──────────────────────────",
    ]
    if len(crit) > 0:
        lines.append(f"  ⚡ Upgrade SKU or scale out for {len(crit)} critical IOPS accounts.")
    if len(warn) > 0:
        lines.append(f"  📊 Review capacity planning for {len(warn)} warning accounts.")
    if n_idle > 0:
        lines.append(f"  🗑️  Evaluate decommissioning {n_idle} idle (zero-transaction) accounts.")
    if n_sec > 0:
        lines.append(f"  🔒 Audit {n_sec} accounts with no capacity data for security posture.")
    lines.append("  📈 Consider Premium SKU for accounts with consistent IOPS > 10,000.")
    lines.append("  🌍 Review geo-distribution: consolidate low-usage regions where possible.")
    return lines


def s_health_matrix(df):
    lines = [sec("HEALTH MATRIX — SKU × STATUS")]
    pivot = pd.crosstab(df["_sku"], df["_health"])
    col_order = [c for c in ["Critical","Warning","Healthy","Unknown","Idle"] if c in pivot.columns]
    pivot = pivot[col_order]

    icons = {"Critical":"🔴","Warning":"🟡","Healthy":"🟢","Unknown":"⚪","Idle":"💤"}
    hdr_parts = [f"  {'SKU':<28}"]
    for c in col_order:
        hdr_parts.append(f"  {icons.get(c,'')}{c:>10}")
    hdr_parts.append(f"  {'Total':>7}")
    lines += ["".join(hdr_parts), "  " + hr("-", W+20)]

    for sku, row in pivot.iterrows():
        parts = [f"  {sku:<28}"]
        for c in col_order:
            parts.append(f"  {row.get(c, 0):>12,}")
        parts.append(f"  {row.sum():>7,}")
        lines.append("".join(parts))
    return lines


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main():
    path = sys.argv[1] if len(sys.argv) > 1 else IOPS_FILE

    print("\n" + "=" * 60)
    print("  AZURE STORAGE & IOPS REPORT — Loading …")
    print("=" * 60)

    df = load_data(path)
    df = enrich(df)
    ts = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")

    all_lines = []
    all_lines += s_overview(df, ts, path)
    all_lines += s_sku_breakdown(df)
    all_lines += s_location_breakdown(df)
    all_lines += s_iops_analysis(df)
    all_lines += s_top_iops(df)
    all_lines += s_iops_critical(df)
    all_lines += s_throughput(df)
    all_lines += s_capacity(df)
    all_lines += s_latency(df)
    all_lines += s_transactions(df)
    all_lines += s_security(df)
    all_lines += s_idle(df)
    all_lines += s_health_matrix(df)
    all_lines += s_recommendations(df)

    # Footer
    all_lines += [
        "",
        hr("="),
        f"  Source : {path}",
        f"  Report generated at {ts}",
        hr("="),
    ]

    report = "\n".join(all_lines)

    ts_file  = datetime.utcnow().strftime("%Y%m%d_%H%M%S")
    out_path = f"storage_iops_report_{ts_file}.txt"
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(report)

    print(f"\n  ✅  Report written → {out_path}\n")
    # preview
    preview_lines = all_lines[:80]
    print("\n".join(preview_lines))
    print("\n  … (truncated — open the file for the full report)")

if __name__ == "__main__":
    main()
