"""
Azure Storage IOPS & Performance Summary Generator
====================================================
Reads  : IOPS-Report.csv  (sheets: "Complete Report", "IOPS Analysis",
                            "Throughput Analysis", "Latency Analysis")
Writes : <basename>_summary.txt   — human-readable report matching the
                                    enhanced-summary format

Calculations produced
---------------------
  OVERVIEW
    • Total accounts, total used capacity, avg availability,
      avg E2E latency, total transactions

  SKU / REPLICATION BREAKDOWN
    • Count + total GB per SKU

  IOPS ANALYSIS
    • Total possible IOPS   (sum of SKU_MaxIOPS_Reference)
    • Total actual IOPS     (sum of EstimatedIOPS)
    • Overall IOPS utilisation %
    • IOPS headroom remaining
    • Per-SKU IOPS table
    • High IOPS accounts > threshold
    • Low  IOPS accounts (non-zero bottom 10)
    • Critical / Warning / Healthy breakdown count

  THROUGHPUT ANALYSIS
    • Total Ingress GB, Egress GB, combined throughput
    • Top 20 by Ingress, top 20 by Egress
    • Per-SKU throughput table

  CAPACITY UTILISATION
    • Top 20 by max used capacity
    • Top 20 by min used capacity (non-zero)
    • Over-utilised  (>= 90%)
    • Under-utilised (<= 80%)

  LATENCY ANALYSIS
    • High / Low E2E latency
    • High / Low server latency
    • High / Low file E2E latency
    • High / Low file server latency
    • Low availability accounts

USAGE
-----
    pip install pandas openpyxl

    python generate_iops_summary.py
    python generate_iops_summary.py --input  IOPS-Report.csv
    python generate_iops_summary.py --output my_summary.txt
    python generate_iops_summary.py --hours  48
    python generate_iops_summary.py --iops-threshold  500
    python generate_iops_summary.py --latency-threshold  200
"""

import argparse
import sys
from datetime import datetime, timezone
from pathlib import Path

# ── dependency check ──────────────────────────────────────────────────────────
MISSING = []
try:
    import pandas as pd
except ImportError:
    MISSING.append("pandas")
try:
    import openpyxl  # noqa: F401  (needed by pandas for xlsx)
except ImportError:
    MISSING.append("openpyxl")

if MISSING:
    print("[ERROR] Missing: " + ", ".join(MISSING))
    print("  pip install " + " ".join(MISSING))
    sys.exit(1)

# ── defaults ──────────────────────────────────────────────────────────────────
DEFAULT_INPUT            = "IOPS-Report.csv"
DEFAULT_HOURS            = 24
DEFAULT_IOPS_THRESHOLD   = 1_000     # high-IOPS alert level
DEFAULT_LATENCY_THRESHOLD= 500       # ms — high latency alert
DEFAULT_UTIL_OVER        = 90        # %
DEFAULT_UTIL_UNDER       = 80        # %
DEFAULT_AVAIL_THRESHOLD  = 99.9      # %

# ── SKU reference table ───────────────────────────────────────────────────────
SKU_MAX_IOPS: dict[str, int] = {
    "PREMIUM_LRS":    100_000,
    "PREMIUM_ZRS":    100_000,
    "PREMIUMV2_LRS":   80_000,
    "PREMIUMV2_ZRS":   80_000,
    "STANDARD_LRS":    20_000,
    "STANDARD_GRS":    20_000,
    "STANDARD_ZRS":    20_000,
    "STANDARD_RAGRS":  20_000,
    "STANDARD_RAGZRS": 20_000,
    "STANDARDV2_LRS":  20_000,
    "STANDARDV2_GRS":  20_000,
}

SKU_MAX_THROUGHPUT_MBPS: dict[str, int] = {
    "PREMIUM_LRS":    6_250,
    "PREMIUM_ZRS":    6_250,
    "PREMIUMV2_LRS":  2_000,
    "PREMIUMV2_ZRS":  2_000,
    "STANDARD_LRS":   3_125,
    "STANDARD_GRS":   3_125,
    "STANDARD_ZRS":   6_250,
    "STANDARD_RAGRS":  3_125,
    "STANDARD_RAGZRS": 6_250,
    "STANDARDV2_LRS":  3_125,
    "STANDARDV2_GRS":  3_125,
}


# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def fmt_gb(v) -> str:
    try:
        return f"{float(v):>14,.2f} GB"
    except (TypeError, ValueError):
        return f"{'N/A':>17}"


def fmt_ms(v) -> str:
    try:
        return f"{float(v):>10.2f} ms"
    except (TypeError, ValueError):
        return f"{'N/A':>13}"


def fmt_iops(v) -> str:
    try:
        return f"{int(float(v)):>10,} IOPS"
    except (TypeError, ValueError):
        return f"{'N/A':>15}"


def to_float(v, default=0.0) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def coalesce_col(df: pd.DataFrame, *candidates: str) -> pd.Series:
    """Return the first candidate column that exists in df; else NaN series."""
    for c in candidates:
        if c in df.columns:
            return pd.to_numeric(df[c], errors="coerce")
    return pd.Series([float("nan")] * len(df), index=df.index)


def banner(title: str, width: int = 72) -> str:
    return "-" * width + "\n  " + title + "\n" + "-" * width


def header(title: str, width: int = 72) -> str:
    return "=" * width + "\n  " + title + "\n" + "=" * width


def load_sheet(path: str, sheet: str) -> pd.DataFrame | None:
    """Try to load a sheet; return None and warn on failure."""
    try:
        df = pd.read_excel(path, sheet_name=sheet)
        df.columns = [str(c).strip() for c in df.columns]
        return df
    except Exception as e:
        print(f"  [WARN] Could not load sheet '{sheet}': {e}")
        return None


def load_csv(path: str) -> pd.DataFrame | None:
    try:
        df = pd.read_csv(path, low_memory=False)
        df.columns = [str(c).strip() for c in df.columns]
        return df
    except Exception as e:
        print(f"  [ERROR] Could not load CSV '{path}': {e}")
        return None


# ══════════════════════════════════════════════════════════════════════════════
#  COLUMN RESOLUTION
#  The script accepts both the xlsx multi-sheet layout AND a single flat CSV.
#  Column names are resolved with fallback aliases so minor renames don't break.
# ══════════════════════════════════════════════════════════════════════════════

# Map from logical name → list of possible column name variants
COL_ALIASES: dict[str, list[str]] = {
    "account":        ["AccountName",     "Account Name", "StorageAccount", "Name"],
    "sku":            ["SKU_Name",         "SKU Name",     "Sku",  "sku_name"],
    "used_gb":        ["UsedCapacityGB",   "UsedCapacity_GB", "Used Capacity GB",
                       "UsedCapacity_Average_GB", "used_capacity_gb"],
    "alloc_gb":       ["AllocatedCapacityGB", "Allocated Capacity GB",
                       "AllocatedCapacity_GB", "allocated_capacity_gb"],
    "util_pct":       ["UtilizationPct",   "Utilization %",  "Utilization Pct",
                       "UtilizationPct_derived"],
    "iops_actual":    ["EstimatedIOPS",    "Estimated IOPS", "ActualIOPS",
                       "Actual IOPS",      "iops_actual", "IOPS"],
    "iops_max":       ["SKU_MaxIOPS_Reference", "Max IOPS",  "MaxIOPS_SKU",
                       "Max IOPS (SKU)",   "iops_max"],
    "iops_util_pct":  ["IOPSUtilPct",      "IOPS Util %",   "iops_util_pct"],
    "iops_status":    ["IOPSStatus",       "IOPS Status",   "iops_status"],
    "ingress_gb":     ["Ingress_GB",       "Ingress GB",    "Ingress_Total_GB",
                       "IngressGB",        "ingress_gb"],
    "egress_gb":      ["Egress_GB",        "Egress GB",     "Egress_Total_GB",
                       "EgressGB",         "egress_gb"],
    "transactions":   ["Transactions_Total", "Transactions", "transactions_total"],
    "availability":   ["Availability_Average", "Availability %", "Availability",
                       "availability_avg"],
    "e2e_latency":    ["SuccessE2ELatency_Average", "E2E Latency ms",
                       "SuccessE2ELatencyMs", "e2e_latency_ms"],
    "server_latency": ["SuccessServerLatency_Average", "Server Latency ms",
                       "SuccessServerLatencyMs", "server_latency_ms"],
    "file_e2e":       ["FileSuccessE2ELatency_Average", "File E2E Latency ms",
                       "FileSuccessE2ELatencyMs"],
    "file_server":    ["FileSuccessServerLatency_Average", "File Server Latency ms",
                       "FileSuccessServerLatencyMs"],
    "wasted_gb":      ["WastedCapacityGB", "Wasted GB", "wasted_gb"],
    "throughput_mbps":["Throughput_MBps",  "Throughput MBps", "throughput_mbps"],
    "provisioned_iops": ["FileShareProvisionedIOPS_Average",
                          "Provisioned IOPS", "provisioned_iops"],
    "provisioned_bw":   ["FileShareProvisionedBandwidthMiBps_Average",
                          "Provisioned BW MiBps", "provisioned_bandwidth_mibps"],
}


def resolve(df: pd.DataFrame, key: str) -> pd.Series:
    """Resolve a logical column key to a numeric Series using alias list."""
    for name in COL_ALIASES.get(key, [key]):
        if name in df.columns:
            return pd.to_numeric(df[name], errors="coerce")
    return pd.Series([float("nan")] * len(df), index=df.index)


def resolve_str(df: pd.DataFrame, key: str) -> pd.Series:
    """Resolve a logical column key to a string Series."""
    for name in COL_ALIASES.get(key, [key]):
        if name in df.columns:
            return df[name].astype(str).str.strip()
    return pd.Series([""] * len(df), index=df.index)


# ══════════════════════════════════════════════════════════════════════════════
#  SECTION GENERATORS
# ══════════════════════════════════════════════════════════════════════════════

def section_overview(df: pd.DataFrame, hours: int) -> str:
    lines = [banner("OVERVIEW")]
    n           = len(df)
    used        = resolve(df, "used_gb")
    avail       = resolve(df, "availability")
    e2e         = resolve(df, "e2e_latency")
    tx          = resolve(df, "transactions")

    lines.append(f"  Total Storage Accounts : {n:,}")
    lines.append(f"  Total Used Capacity    : {used.sum():>15,.2f} GB")
    lines.append(f"  Avg Availability       : {avail.mean():.1f}%"
                 if avail.notna().any() else "  Avg Availability       : N/A")
    lines.append(f"  Avg E2E Latency        : {e2e.mean():.2f} ms"
                 if e2e.notna().any() else "  Avg E2E Latency        : N/A")
    lines.append(f"  Total Transactions     : {tx.sum():,.1f}"
                 if tx.notna().any() else "  Total Transactions     : N/A")
    return "\n".join(lines)


def section_sku_breakdown(df: pd.DataFrame) -> str:
    lines = [banner("SKU / REPLICATION BREAKDOWN")]
    sku  = resolve_str(df, "sku")
    used = resolve(df, "used_gb")
    grp  = df.assign(_sku=sku, _used=used).groupby("_sku")
    rows = grp.agg(count=("_sku", "size"), total_gb=("_used", "sum"))
    rows = rows.sort_values("total_gb", ascending=False)
    for name, row in rows.iterrows():
        lines.append(
            f"  {name:<36} : {int(row['count']):>4} accounts, "
            f"{row['total_gb']:>13,.2f} GB"
        )
    return "\n".join(lines)


def section_iops(df: pd.DataFrame, threshold: int) -> str:
    lines = [banner("IOPS ANALYSIS")]

    sku        = resolve_str(df, "sku")
    actual     = resolve(df, "iops_actual")
    account    = resolve_str(df, "account")
    iops_status= resolve_str(df, "iops_status")

    # ── possible IOPS: look up SKU table; fallback to stored iops_max column ──
    max_col    = resolve(df, "iops_max")
    possible   = pd.to_numeric(
        sku.str.upper().map(SKU_MAX_IOPS), errors="coerce"
    ).fillna(max_col).fillna(0)

    total_possible = possible.sum()
    total_actual   = actual.fillna(0).sum()
    overall_pct    = (total_actual / total_possible * 100) if total_possible > 0 else 0
    headroom       = total_possible - total_actual

    lines.append(f"  Total Possible IOPS (SKU max × accounts) : {total_possible:>14,.0f}")
    lines.append(f"  Total Actual   IOPS (sum EstimatedIOPS)  : {total_actual:>14,.0f}")
    lines.append(f"  Overall IOPS Utilisation                 : {overall_pct:>13.2f} %")
    lines.append(f"  IOPS Headroom Remaining                  : {headroom:>14,.0f}")
    lines.append("")

    # ── per-SKU IOPS table ────────────────────────────────────────────────────
    tmp = df.assign(
        _sku=sku, _actual=actual.fillna(0), _possible=possible
    ).groupby("_sku").agg(
        count=("_sku",     "size"),
        actual=("_actual", "sum"),
        possible=("_possible", "sum"),
    )
    tmp["util_pct"] = (tmp["actual"] / tmp["possible"] * 100).where(tmp["possible"] > 0)
    tmp = tmp.sort_values("actual", ascending=False)

    lines.append(f"  {'SKU':<30} {'Accounts':>8}  {'Possible IOPS':>15}  "
                 f"{'Actual IOPS':>12}  {'Util %':>7}")
    lines.append("  " + "-" * 78)
    for name, row in tmp.iterrows():
        util_str = f"{row['util_pct']:.2f}%" if pd.notna(row["util_pct"]) else "  N/A "
        lines.append(
            f"  {name:<30} {int(row['count']):>8,}  "
            f"{row['possible']:>15,.0f}  "
            f"{row['actual']:>12,.0f}  "
            f"{util_str:>7}"
        )
    lines.append("")

    # ── IOPS status summary ───────────────────────────────────────────────────
    if iops_status.str.strip().str.lower().ne("").any():
        for status in ["Critical", "Warning", "Healthy", "Unknown"]:
            cnt = (iops_status.str.lower() == status.lower()).sum()
            lines.append(f"  {status:<12} : {cnt:>4} accounts")
        lines.append("")

    # ── high IOPS ─────────────────────────────────────────────────────────────
    lines.append(banner(f"HIGH IOPS ACCOUNTS — EstimatedIOPS > {threshold:,}"))
    high = df.assign(_a=account, _iops=actual).dropna(subset=["_iops"])
    high = high[high["_iops"] >= threshold].sort_values("_iops", ascending=False)
    if high.empty:
        lines.append(f"  None — no accounts exceed {threshold:,} IOPS")
    else:
        for _, r in high.iterrows():
            lines.append(f"  {r['_a']:<48} {int(r['_iops']):>10,} IOPS")
    lines.append("")

    # ── low IOPS (non-zero bottom 10) ─────────────────────────────────────────
    lines.append(banner("LOW IOPS ACCOUNTS — EstimatedIOPS — Bottom 10 (non-zero)"))
    low = df.assign(_a=account, _iops=actual).dropna(subset=["_iops"])
    low = low[low["_iops"] > 0].nsmallest(10, "_iops")
    if low.empty:
        lines.append("  None")
    else:
        for _, r in low.iterrows():
            lines.append(f"  {r['_a']:<48} {int(r['_iops']):>10,} IOPS")

    return "\n".join(lines)


def section_throughput(df: pd.DataFrame) -> str:
    lines = [banner("THROUGHPUT ANALYSIS")]

    account  = resolve_str(df, "account")
    ingress  = resolve(df, "ingress_gb")
    egress   = resolve(df, "egress_gb")
    sku      = resolve_str(df, "sku")

    total_in  = ingress.fillna(0).sum()
    total_out = egress.fillna(0).sum()
    total_bw  = total_in + total_out

    # Possible throughput (SKU table)
    possible_mbps = pd.to_numeric(
        sku.str.upper().map(SKU_MAX_THROUGHPUT_MBPS), errors="coerce"
    ).fillna(0)
    total_possible_mbps = possible_mbps.sum()

    lines.append(f"  Total Ingress                            : {total_in:>14,.2f} GB")
    lines.append(f"  Total Egress                             : {total_out:>14,.2f} GB")
    lines.append(f"  Total Combined Throughput                : {total_bw:>14,.2f} GB")
    lines.append(f"  Total Possible Throughput (SKU limits)   : {total_possible_mbps:>10,.0f} MBps")
    lines.append("")

    # ── Per-SKU throughput table ──────────────────────────────────────────────
    tmp = df.assign(
        _sku=sku, _in=ingress.fillna(0), _out=egress.fillna(0),
        _possible=possible_mbps
    ).groupby("_sku").agg(
        count=("_sku",      "size"),
        ingress=("_in",     "sum"),
        egress=("_out",     "sum"),
        possible=("_possible", "sum"),
    )
    tmp["total"] = tmp["ingress"] + tmp["egress"]
    tmp = tmp.sort_values("total", ascending=False)

    lines.append(f"  {'SKU':<30} {'Accounts':>8}  {'Ingress GB':>12}  "
                 f"{'Egress GB':>12}  {'Total GB':>10}  {'Max MBps':>10}")
    lines.append("  " + "-" * 84)
    for name, row in tmp.iterrows():
        lines.append(
            f"  {name:<30} {int(row['count']):>8,}  "
            f"{row['ingress']:>12,.2f}  "
            f"{row['egress']:>12,.2f}  "
            f"{row['total']:>10,.2f}  "
            f"{row['possible']:>10,.0f}"
        )
    lines.append("")

    # ── Top 20 by ingress ─────────────────────────────────────────────────────
    lines.append(banner("TOP 20 BY INGRESS"))
    top_in = df.assign(_a=account, _in=ingress).dropna(subset=["_in"])
    top_in = top_in.nlargest(20, "_in")
    if top_in.empty:
        lines.append("  No ingress data available")
    else:
        for _, r in top_in.iterrows():
            lines.append(f"  {r['_a']:<48}  Ingress: {r['_in']:>12,.2f} GB")
    lines.append("")

    # ── Top 20 by egress ──────────────────────────────────────────────────────
    lines.append(banner("TOP 20 BY EGRESS"))
    top_out = df.assign(_a=account, _out=egress).dropna(subset=["_out"])
    top_out = top_out.nlargest(20, "_out")
    if top_out.empty:
        lines.append("  No egress data available")
    else:
        for _, r in top_out.iterrows():
            lines.append(f"  {r['_a']:<48}  Egress: {r['_out']:>13,.2f} GB")

    return "\n".join(lines)


def section_capacity(df: pd.DataFrame, over_pct: float, under_pct: float) -> str:
    lines = []

    account = resolve_str(df, "account")
    used    = resolve(df, "used_gb")
    alloc   = resolve(df, "alloc_gb")
    wasted  = resolve(df, "wasted_gb")

    # Derive utilisation where possible
    util = (used / alloc * 100).where(alloc > 0)

    def _row(name, u, a, ut, w=None):
        w_str = f"  Wasted: {w:,.2f} GB" if (w is not None and pd.notna(w)) else ""
        ut_str = f"{ut:.2f}%" if pd.notna(ut) else "N/A"
        return (f"  {name:<44}  Used: {u:>14,.2f} GB"
                f"  Allocated: {a:>14,.2f} GB"
                f"  Util: {ut_str}{w_str}")

    # ── Top 20 max capacity ───────────────────────────────────────────────────
    lines.append(banner("TOP 20 BY MAXIMUM USED CAPACITY  [Used / Allocated]"))
    tmp = df.assign(_a=account, _u=used, _al=alloc, _ut=util)
    top = tmp.nlargest(20, "_u")
    if top.empty:
        lines.append("  No capacity data available")
    else:
        for _, r in top.iterrows():
            lines.append(_row(r["_a"], r["_u"], r["_al"], r["_ut"]))
    lines.append("")

    # ── Top 20 min capacity (non-zero) ────────────────────────────────────────
    lines.append(banner("TOP 20 BY MINIMUM USED CAPACITY (non-zero)  [Used / Allocated]"))
    bottom = tmp[tmp["_u"] > 0].nsmallest(20, "_u")
    if bottom.empty:
        lines.append("  No data")
    else:
        for _, r in bottom.iterrows():
            lines.append(_row(r["_a"], r["_u"], r["_al"], r["_ut"]))
    lines.append("")

    # ── Over-utilised ─────────────────────────────────────────────────────────
    over_mask = util >= over_pct
    over_count = int(over_mask.sum())
    lines.append(banner(
        f"OVER-UTILIZED ACCOUNTS — Util >= {over_pct:.0f}%  [Used / Allocated]"
        f"  |  {over_count} accounts  ⚠ Capacity expansion needed"
    ))
    over = tmp[over_mask].sort_values("_ut", ascending=False)
    if over.empty:
        lines.append(f"  None — no accounts at or above {over_pct:.0f}% utilisation")
    else:
        for _, r in over.iterrows():
            lines.append(_row(r["_a"], r["_u"], r["_al"], r["_ut"]))
    lines.append("")

    # ── Under-utilised ────────────────────────────────────────────────────────
    under_mask = (util <= under_pct) & (used > 0)
    under_count = int(under_mask.sum())
    lines.append(banner(
        f"UNDER-UTILIZED ACCOUNTS — Util <= {under_pct:.0f}%  [Used / Allocated]"
        f"  |  {under_count} accounts  ℹ Over-provisioned / wasted capacity"
    ))
    under = tmp[under_mask].sort_values("_ut")
    if under.empty:
        lines.append(f"  None — no accounts at or below {under_pct:.0f}% utilisation")
    else:
        w_col = wasted
        for idx, r in under.iterrows():
            w_val = w_col.iloc[idx] if idx < len(w_col) else float("nan")
            lines.append(_row(r["_a"], r["_u"], r["_al"], r["_ut"], w_val))

    return "\n".join(lines)


def section_latency(df: pd.DataFrame, latency_threshold: float) -> str:
    lines = []

    account = resolve_str(df, "account")
    e2e     = resolve(df, "e2e_latency")
    srv     = resolve(df, "server_latency")
    f_e2e   = resolve(df, "file_e2e")
    f_srv   = resolve(df, "file_server")

    def _latency_section(title_high, title_low, series, threshold,
                         extra_col=None, extra_label="Server"):
        out = []
        # High
        out.append(banner(f"{title_high} > {threshold:.0f} ms"))
        hi = df.assign(_a=account, _v=series).dropna(subset=["_v"])
        hi = hi[hi["_v"] > threshold].sort_values("_v", ascending=False)
        if hi.empty:
            out.append(f"  None — no accounts exceed threshold")
        else:
            for _, r in hi.iterrows():
                extra = ""
                if extra_col is not None:
                    ev = to_float(extra_col.iloc[r.name] if r.name < len(extra_col) else float("nan"))
                    if ev > 0:
                        extra = f"   {extra_label}: {ev:.2f} ms"
                out.append(f"  {r['_a']:<48} {r['_v']:>10.2f} ms{extra}")
        out.append("")

        # Low bottom 10
        out.append(banner(f"{title_low} — Bottom 10"))
        lo = df.assign(_a=account, _v=series).dropna(subset=["_v"])
        lo = lo[lo["_v"] > 0].nsmallest(10, "_v")
        if lo.empty:
            out.append("  No data available")
        else:
            for _, r in lo.iterrows():
                out.append(f"  {r['_a']:<48} {r['_v']:>10.2f} ms")
        return "\n".join(out)

    lines.append(_latency_section(
        "HIGH E2E LATENCY ACCOUNTS — SuccessE2ELatencyMs",
        "LOW E2E LATENCY ACCOUNTS — SuccessE2ELatencyMs",
        e2e, latency_threshold, extra_col=srv, extra_label="Server"
    ))
    lines.append("")
    lines.append(_latency_section(
        "HIGH SERVER LATENCY — SuccessServerLatencyMs",
        "LOW SERVER LATENCY — SuccessServerLatencyMs",
        srv, latency_threshold
    ))
    lines.append("")
    lines.append(_latency_section(
        "HIGH FILE E2E LATENCY — FileSuccessE2ELatencyMs",
        "LOW FILE E2E LATENCY — FileSuccessE2ELatencyMs",
        f_e2e, latency_threshold, extra_col=f_srv, extra_label="File Server"
    ))
    lines.append("")
    lines.append(_latency_section(
        "HIGH FILE SERVER LATENCY — FileSuccessServerLatencyMs",
        "LOW FILE SERVER LATENCY — FileSuccessServerLatencyMs",
        f_srv, latency_threshold
    ))

    return "\n".join(lines)


def section_availability(df: pd.DataFrame, threshold: float) -> str:
    lines = [banner(f"LOW AVAILABILITY ACCOUNTS (< {threshold}%)")]
    account = resolve_str(df, "account")
    avail   = resolve(df, "availability")

    lo = df.assign(_a=account, _av=avail).dropna(subset=["_av"])
    lo = lo[lo["_av"] < threshold].sort_values("_av")
    if lo.empty:
        lines.append(f"  None — all accounts at {threshold}%+ availability")
    else:
        for _, r in lo.iterrows():
            lines.append(f"  {r['_a']:<48}  {r['_av']:>8.3f}%")
    return "\n".join(lines)


def section_security(df: pd.DataFrame) -> str:
    """If security columns exist, add a quick security overview."""
    score_col = None
    for c in ["SecurityScore_10", "Security Score", "security_score"]:
        if c in df.columns:
            score_col = c
            break
    if score_col is None:
        return ""

    lines = [banner("SECURITY SCORE OVERVIEW")]
    scores = pd.to_numeric(df[score_col], errors="coerce")
    account = resolve_str(df, "account")

    lines.append(f"  Avg Security Score : {scores.mean():.2f} / 10")
    lines.append(f"  Min Security Score : {scores.min():.0f} / 10")
    lines.append(f"  Max Security Score : {scores.max():.0f} / 10")
    lines.append("")

    # Bottom 10 by score
    lines.append("  --- Bottom 10 accounts by security score ---")
    tmp = df.assign(_a=account, _s=scores).dropna(subset=["_s"])
    for _, r in tmp.nsmallest(10, "_s").iterrows():
        lines.append(f"  {r['_a']:<48}  Score: {int(r['_s'])}/10")

    return "\n".join(lines)


def section_provisioned_file(df: pd.DataFrame) -> str:
    """Premium Files: provisioned IOPS vs actual."""
    prov_iops = resolve(df, "provisioned_iops")
    if prov_iops.isna().all():
        return ""

    actual   = resolve(df, "iops_actual")
    prov_bw  = resolve(df, "provisioned_bw")
    account  = resolve_str(df, "account")

    lines = [banner("PREMIUM FILE SHARES — PROVISIONED vs ACTUAL IOPS")]
    lines.append(f"  Total Provisioned IOPS : {prov_iops.sum():>12,.0f}")
    lines.append(f"  Total Actual    IOPS   : {actual.sum():>12,.0f}")
    lines.append(f"  Total Provisioned BW   : {prov_bw.sum():>12,.0f} MiBps")
    lines.append("")

    tmp = df.assign(_a=account, _pi=prov_iops, _ai=actual).dropna(subset=["_pi"])
    tmp = tmp[tmp["_pi"] > 0].sort_values("_pi", ascending=False).head(20)
    if not tmp.empty:
        lines.append(f"  {'Account':<44}  {'Provisioned':>12}  {'Actual':>10}  {'Util %':>7}")
        lines.append("  " + "-" * 78)
        for _, r in tmp.iterrows():
            ut = (r["_ai"] / r["_pi"] * 100) if r["_pi"] > 0 else float("nan")
            ut_str = f"{ut:.1f}%" if pd.notna(ut) else "N/A"
            lines.append(
                f"  {r['_a']:<44}  {r['_pi']:>12,.0f}  "
                f"{r['_ai']:>10,.0f}  {ut_str:>7}"
            )
    return "\n".join(lines)


# ══════════════════════════════════════════════════════════════════════════════
#  LOAD  — handle xlsx multi-sheet OR flat CSV
# ══════════════════════════════════════════════════════════════════════════════

def load_data(path: str) -> pd.DataFrame:
    """
    Strategy:
      1. If xlsx → try "Complete Report" sheet; merge in extra columns from
         IOPS Analysis, Throughput Analysis, Latency Analysis sheets.
      2. If csv  → load directly.
    """
    ext = Path(path).suffix.lower()

    if ext in (".xlsx", ".xlsm", ".xls"):
        print(f"[INFO] Loading Excel: {path}")
        base = load_sheet(path, "Complete Report")
        if base is None:
            # Try first sheet as fallback
            try:
                base = pd.read_excel(path, sheet_name=0)
                base.columns = [str(c).strip() for c in base.columns]
                print("  [INFO] Fell back to first sheet")
            except Exception as e:
                print(f"  [FATAL] Cannot read workbook: {e}")
                sys.exit(1)

        # Merge supplementary sheets on AccountName
        for sheet in ["IOPS Analysis", "Throughput Analysis", "Latency Analysis"]:
            extra = load_sheet(path, sheet)
            if extra is None:
                continue
            # Find join key
            join_key = None
            for c in COL_ALIASES["account"]:
                if c in extra.columns and c in base.columns:
                    join_key = c
                    break
            if join_key is None:
                print(f"  [WARN] No common join key found for sheet '{sheet}', skipping.")
                continue
            # Only bring in new columns
            new_cols = [c for c in extra.columns
                        if c not in base.columns and c != join_key]
            if new_cols:
                base = base.merge(extra[[join_key] + new_cols],
                                  on=join_key, how="left")
                print(f"  [INFO] Merged {len(new_cols)} extra columns from '{sheet}'")

        return base

    else:  # csv
        print(f"[INFO] Loading CSV: {path}")
        df = load_csv(path)
        if df is None:
            sys.exit(1)
        return df


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

def generate_report(args) -> None:
    # ── load ──────────────────────────────────────────────────────────────────
    df = load_data(args.input)
    print(f"[INFO] Loaded {len(df):,} rows, {len(df.columns)} columns")

    # Derive utilisation & wasted if not present
    used  = resolve(df, "used_gb")
    alloc = resolve(df, "alloc_gb")
    if "UtilizationPct" not in df.columns:
        df["UtilizationPct"] = (used / alloc * 100).where(alloc > 0)
    if "WastedCapacityGB" not in df.columns:
        df["WastedCapacityGB"] = (alloc - used).where(alloc > 0)

    # ── determine output path ─────────────────────────────────────────────────
    if args.output:
        out_path = args.output
    else:
        stem = Path(args.input).stem
        out_path = f"{stem}_summary.txt"

    # ── assemble report ───────────────────────────────────────────────────────
    ts_str = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    W = 72

    blocks = []
    blocks.append(
        "=" * W + "\n"
        "  AZURE STORAGE PERFORMANCE & METRICS REPORT — ENHANCED SUMMARY\n"
        + "=" * W + "\n"
        f"  Generated At     : {ts_str}\n"
        f"  Source File      : {args.input}\n"
        f"  Metrics Window   : Last {args.hours} hours\n"
        f"  Total Rows       : {len(df):,}"
    )

    blocks.append(section_overview(df, args.hours))
    blocks.append(section_sku_breakdown(df))

    # IOPS
    blocks.append(
        "=" * W + "\n"
        "  IOPS ANALYSIS\n"
        + "=" * W
    )
    blocks.append(section_iops(df, args.iops_threshold))

    # Throughput
    blocks.append(
        "=" * W + "\n"
        "  THROUGHPUT ANALYSIS\n"
        + "=" * W
    )
    blocks.append(section_throughput(df))

    # Capacity
    blocks.append(
        "=" * W + "\n"
        "  CAPACITY UTILISATION\n"
        + "=" * W
    )
    blocks.append(section_capacity(df, args.util_over, args.util_under))

    # Latency
    blocks.append(
        "=" * W + "\n"
        "  LATENCY ANALYSIS\n"
        + "=" * W
    )
    blocks.append(section_latency(df, args.latency_threshold))

    # Availability
    blocks.append(section_availability(df, args.avail_threshold))

    # Optional sections
    sec_security = section_security(df)
    if sec_security:
        blocks.append(sec_security)

    sec_prem = section_provisioned_file(df)
    if sec_prem:
        blocks.append(sec_prem)

    # Footer
    blocks.append(
        "=" * W + "\n"
        f"  Source File : {args.input}\n"
        f"  Output      : {out_path}\n"
        + "=" * W
    )

    # ── write ─────────────────────────────────────────────────────────────────
    report_text = "\n\n".join(blocks)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(report_text + "\n")

    print(f"[DONE] Report written → {out_path}")


def main():
    p = argparse.ArgumentParser(
        description="Generate an Azure Storage IOPS & performance summary report.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    p.add_argument("--input",  "-i", default=DEFAULT_INPUT,
                   help=f"Input xlsx/csv file (default: {DEFAULT_INPUT})")
    p.add_argument("--output", "-o", default=None,
                   help="Output .txt path (default: <input_stem>_summary.txt)")
    p.add_argument("--hours",  "-H", type=int, default=DEFAULT_HOURS,
                   help=f"Metrics window label in hours (default: {DEFAULT_HOURS})")
    p.add_argument("--iops-threshold", type=int, default=DEFAULT_IOPS_THRESHOLD,
                   help=f"High-IOPS alert threshold (default: {DEFAULT_IOPS_THRESHOLD:,})")
    p.add_argument("--latency-threshold", type=float, default=DEFAULT_LATENCY_THRESHOLD,
                   help=f"High-latency alert threshold ms (default: {DEFAULT_LATENCY_THRESHOLD})")
    p.add_argument("--util-over",  type=float, default=DEFAULT_UTIL_OVER,
                   help=f"Over-utilised threshold %% (default: {DEFAULT_UTIL_OVER})")
    p.add_argument("--util-under", type=float, default=DEFAULT_UTIL_UNDER,
                   help=f"Under-utilised threshold %% (default: {DEFAULT_UTIL_UNDER})")
    p.add_argument("--avail-threshold", type=float, default=DEFAULT_AVAIL_THRESHOLD,
                   help=f"Low-availability threshold %% (default: {DEFAULT_AVAIL_THRESHOLD})")

    args = p.parse_args()

    if not Path(args.input).exists():
        print(f"[ERROR] Input file not found: {args.input}")
        print("  Place IOPS-Report.csv (or .xlsx) in the same folder as this script,")
        print("  or pass --input path/to/your/file.csv")
        sys.exit(1)

    generate_report(args)


if __name__ == "__main__":
    main()