"""
Azure Storage IOPS & Performance Analyser
==========================================
Reads  IOPS-Report.xlsx  (sheets: "Complete Report", "IOPS Analysis",
"Throughput Analysis") and produces:

  1.  <basename>_summary.txt   — human-readable report matching your
                                  enhanced-summary format, including every
                                  useful IOPS / throughput / capacity /
                                  latency / availability / security calculation
  2.  <basename>_summary.xlsx  — same data in a formatted Excel workbook
                                  with one tab per section

USAGE
-----
    python iops_analysis.py                          # default: IOPS-Report.xlsx
    python iops_analysis.py --input  MyReport.xlsx
    python iops_analysis.py --input  MyReport.xlsx --out-prefix results/my_run

INSTALL
-------
    pip install pandas openpyxl
"""

import argparse
import sys
from datetime import datetime, timezone
from pathlib import Path

try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import (Font, PatternFill, Alignment,
                                  Border, Side)
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    print(f"[ERROR] Missing package: {exc}")
    print("  pip install pandas openpyxl")
    sys.exit(1)


# ══════════════════════════════════════════════════════════════════════════════
#  COLUMN-NAME RESOLUTION
#  The script tries multiple likely column spellings so it works whether the
#  source is the v1 or v2 collector, or a manually named file.
# ══════════════════════════════════════════════════════════════════════════════

def _first(df: pd.DataFrame, *candidates) -> str | None:
    """Return the first column name that exists in df, else None."""
    for c in candidates:
        if c in df.columns:
            return c
    return None


def _col(df: pd.DataFrame, *candidates) -> pd.Series:
    """Return the Series for the first matching column, else an empty Series."""
    name = _first(df, *candidates)
    if name:
        return pd.to_numeric(df[name], errors="coerce")
    return pd.Series([float("nan")] * len(df), index=df.index)


def _scol(df: pd.DataFrame, *candidates) -> pd.Series:
    """String version — no numeric coercion."""
    name = _first(df, *candidates)
    if name:
        return df[name].fillna("").astype(str)
    return pd.Series([""] * len(df), index=df.index)


# ══════════════════════════════════════════════════════════════════════════════
#  LOAD SHEETS
# ══════════════════════════════════════════════════════════════════════════════

SHEET_ALIASES = {
    "complete": ["Complete Report", "complete report", "Complete", "Data",
                 "All Accounts", "Sheet1"],
    "iops":     ["IOPS Analysis", "IOPS", "iops analysis", "IOPS_Analysis"],
    "thru":     ["Throughput Analysis", "Throughput", "throughput analysis",
                 "Throughput_Analysis"],
}


def load_xlsx(path: str) -> dict[str, pd.DataFrame]:
    """Load all sheets; resolve to logical names 'complete', 'iops', 'thru'."""
    xl = pd.ExcelFile(path, engine="openpyxl")
    raw: dict[str, pd.DataFrame] = {}
    for sheet in xl.sheet_names:
        raw[sheet] = xl.parse(sheet)

    result: dict[str, pd.DataFrame] = {}
    for logical, aliases in SHEET_ALIASES.items():
        for alias in aliases:
            if alias in raw:
                result[logical] = raw[alias].copy()
                break

    # If "complete" sheet not matched, try the first sheet that has >5 columns
    if "complete" not in result:
        for name, df in raw.items():
            if len(df.columns) > 5:
                result["complete"] = df.copy()
                print(f"[WARN] 'Complete Report' sheet not found — using '{name}'")
                break

    if "complete" not in result:
        print(f"[ERROR] Cannot find a usable data sheet in {path}")
        print(f"  Available sheets: {list(raw.keys())}")
        sys.exit(1)

    return result


# ══════════════════════════════════════════════════════════════════════════════
#  CORE ANALYSIS
# ══════════════════════════════════════════════════════════════════════════════

def analyse(sheets: dict[str, pd.DataFrame]) -> dict:
    df = sheets["complete"]
    iops_df  = sheets.get("iops",  df)   # fall back to main sheet
    thru_df  = sheets.get("thru",  df)

    n = len(df)

    # ── Column handles ────────────────────────────────────────────────────────
    C_NAME      = _first(df, "AccountName", "Account Name", "Name", "StorageAccount")
    C_SKU       = _first(df, "SKU_Name", "SKU Name", "SKU", "sku_name")
    C_KIND      = _first(df, "Kind", "Account Kind", "kind")
    C_LOC       = _first(df, "Location", "Region", "location")
    C_RG        = _first(df, "ResourceGroup", "Resource Group", "resourceGroup")
    C_SUB       = _first(df, "SubscriptionName", "Subscription", "subscription_name")
    C_TAGS      = _first(df, "Tags", "tags")
    C_PROV      = _first(df, "ProvisioningState", "Provisioning State")
    C_CREATED   = _first(df, "CreationTime", "Creation Time", "created_time")

    C_USED      = _first(df, "UsedCapacityGB", "UsedCapacity_GB",
                          "Used Capacity GB", "used_capacity_gb")
    C_ALLOC     = _first(df, "AllocatedCapacityGB", "Allocated Capacity GB",
                          "FileShareQuota_GB", "allocated_capacity_gb")
    C_BLOB_CAP  = _first(df, "BlobCapacity_GB", "Blob Capacity GB")
    C_FILE_CAP  = _first(df, "FileCapacity_GB", "File Capacity GB")
    C_QUEUE_CAP = _first(df, "QueueCapacity_GB", "Queue Capacity GB")
    C_TABLE_CAP = _first(df, "TableCapacity_GB", "Table Capacity GB")

    C_AVAIL     = _first(df, "Availability_Average", "Availability_Avg",
                          "Availability", "availability_average")
    C_E2E       = _first(df, "SuccessE2ELatency_Average", "SuccessE2ELatency_Avg",
                          "E2E Latency", "e2e_latency_ms",
                          "SuccessE2ELatency_Average_ms")
    C_SRV       = _first(df, "SuccessServerLatency_Average",
                          "SuccessServerLatency_Avg", "Server Latency",
                          "server_latency_ms")
    C_FILE_E2E  = _first(df, "FileSuccessE2ELatency_Average",
                          "File E2E Latency", "file_e2e_latency_ms")
    C_FILE_SRV  = _first(df, "FileSuccessServerLatency_Average",
                          "File Server Latency", "file_server_latency_ms")

    C_TX        = _first(df, "Transactions_Total", "Transactions",
                          "transactions_total")
    C_INGRESS   = _first(df, "Ingress_GB", "Ingress GB", "ingress_gb")
    C_EGRESS    = _first(df, "Egress_GB", "Egress GB", "egress_gb")

    C_IOPS_EST  = _first(df, "EstimatedIOPS", "Estimated IOPS", "estimated_iops",
                          "ActualIOPS", "Actual IOPS")
    C_IOPS_MAX  = _first(df, "SKU_MaxIOPS_Reference", "Max IOPS SKU",
                          "MaxIOPS_SKU", "max_iops_sku")
    C_IOPS_PCT  = _first(df, "IOPSUtilPct", "IOPS Util%", "iops_util_pct")
    C_IOPS_STS  = _first(df, "IOPSStatus", "IOPS Status", "iops_status")

    C_THRU_MAX  = _first(df, "SKU_MaxThroughputMBps_Reference",
                          "Max Throughput MBps", "max_throughput_mbps")

    C_SEC_SCORE = _first(df, "SecurityScore_10", "Security Score", "security_score")
    C_SEC_FIND  = _first(df, "SecurityFindings", "Security Findings")
    C_HTTPS     = _first(df, "HTTPSTrafficOnly", "HTTPS Only", "https_traffic_only")
    C_TLS       = _first(df, "MinimumTLSVersion", "Min TLS", "minimum_tls_version")
    C_PUB_BLOB  = _first(df, "AllowBlobPublicAccess", "Public Blob Access")
    C_SHARED_KEY= _first(df, "AllowSharedKeyAccess", "Shared Key Access")
    C_PUB_NET   = _first(df, "PublicNetworkAccess", "Public Network")
    C_PE_COUNT  = _first(df, "PrivateEndpoint_Count", "Private Endpoints",
                          "private_endpoint_count")
    C_PE_NAMES  = _first(df, "PrivateEndpoint_Names", "PE Names")
    C_NET_ACL   = _first(df, "NetworkACL_DefaultAction", "Network ACL Default")
    C_UTIL_STS  = _first(df, "UtilizationStatus", "Utilization Status")
    C_GEO_STS   = _first(df, "GeoReplication_Status", "Geo Replication Status")
    C_PROV_IOPS = _first(df, "FileShareProvisionedIOPS_Average",
                          "Provisioned IOPS", "provisioned_iops")
    C_PROV_BW   = _first(df, "FileShareProvisionedBandwidthMiBps_Average",
                          "Provisioned BW MiBps")
    C_ENC_SRC   = _first(df, "Encryption_KeySource", "Encryption Key Source")
    C_BLOB_CNT  = _first(df, "BlobCount_Average", "Blob Count")
    C_CONT_CNT  = _first(df, "ContainerCount_Average", "Container Count")
    C_FILE_CNT  = _first(df, "FileShareCount_Average", "File Share Count")
    C_QUEUE_CNT = _first(df, "QueueCount_Average", "Queue Count")
    C_QUEUE_MSG = _first(df, "QueueMessageCount_Average", "Queue Message Count")
    C_TABLE_CNT = _first(df, "TableCount_Average", "Table Count")
    C_INDEX_CAP = _first(df, "IndexCapacity_GB", "Index Capacity GB")

    # ── Numeric series ────────────────────────────────────────────────────────
    used       = _col(df, C_USED)     if C_USED     else pd.Series(dtype=float)
    alloc      = _col(df, C_ALLOC)    if C_ALLOC    else pd.Series(dtype=float)
    avail      = _col(df, C_AVAIL)    if C_AVAIL    else pd.Series(dtype=float)
    e2e        = _col(df, C_E2E)      if C_E2E      else pd.Series(dtype=float)
    srv        = _col(df, C_SRV)      if C_SRV      else pd.Series(dtype=float)
    file_e2e   = _col(df, C_FILE_E2E) if C_FILE_E2E else pd.Series(dtype=float)
    file_srv   = _col(df, C_FILE_SRV) if C_FILE_SRV else pd.Series(dtype=float)
    tx         = _col(df, C_TX)       if C_TX       else pd.Series(dtype=float)
    ingress    = _col(df, C_INGRESS)  if C_INGRESS  else pd.Series(dtype=float)
    egress     = _col(df, C_EGRESS)   if C_EGRESS   else pd.Series(dtype=float)
    iops_est   = _col(df, C_IOPS_EST) if C_IOPS_EST else pd.Series(dtype=float)
    iops_max_s = _col(df, C_IOPS_MAX) if C_IOPS_MAX else pd.Series(dtype=float)
    iops_pct   = _col(df, C_IOPS_PCT) if C_IOPS_PCT else pd.Series(dtype=float)
    thru_max_s = _col(df, C_THRU_MAX) if C_THRU_MAX else pd.Series(dtype=float)
    sec_score  = _col(df, C_SEC_SCORE)if C_SEC_SCORE else pd.Series(dtype=float)
    pe_count   = _col(df, C_PE_COUNT) if C_PE_COUNT else pd.Series(dtype=float)
    blob_cap   = _col(df, C_BLOB_CAP) if C_BLOB_CAP else pd.Series(dtype=float)
    file_cap   = _col(df, C_FILE_CAP) if C_FILE_CAP else pd.Series(dtype=float)
    queue_cap  = _col(df, C_QUEUE_CAP)if C_QUEUE_CAP else pd.Series(dtype=float)
    table_cap  = _col(df, C_TABLE_CAP)if C_TABLE_CAP else pd.Series(dtype=float)
    prov_iops  = _col(df, C_PROV_IOPS)if C_PROV_IOPS else pd.Series(dtype=float)
    prov_bw    = _col(df, C_PROV_BW)  if C_PROV_BW  else pd.Series(dtype=float)
    blob_cnt   = _col(df, C_BLOB_CNT) if C_BLOB_CNT else pd.Series(dtype=float)
    cont_cnt   = _col(df, C_CONT_CNT) if C_CONT_CNT else pd.Series(dtype=float)
    file_cnt   = _col(df, C_FILE_CNT) if C_FILE_CNT else pd.Series(dtype=float)
    queue_cnt  = _col(df, C_QUEUE_CNT)if C_QUEUE_CNT else pd.Series(dtype=float)
    queue_msg  = _col(df, C_QUEUE_MSG)if C_QUEUE_MSG else pd.Series(dtype=float)
    table_cnt  = _col(df, C_TABLE_CNT)if C_TABLE_CNT else pd.Series(dtype=float)
    index_cap  = _col(df, C_INDEX_CAP)if C_INDEX_CAP else pd.Series(dtype=float)

    names      = _scol(df, C_NAME)    if C_NAME     else pd.Series([""] * n)
    skus       = _scol(df, C_SKU)     if C_SKU      else pd.Series([""] * n)

    # ── Utilisation % (compute if column absent) ──────────────────────────────
    if C_IOPS_PCT and not iops_pct.isna().all():
        util_pct = iops_pct
    elif not iops_est.isna().all() and not iops_max_s.isna().all():
        util_pct = (iops_est / iops_max_s.replace(0, float("nan"))) * 100
    else:
        util_pct = pd.Series([float("nan")] * n, index=df.index)

    cap_util_pct = (used / alloc.replace(0, float("nan"))) * 100 \
                   if not alloc.isna().all() else pd.Series([float("nan")] * n)

    # ── Throughput columns (Ingress+Egress in GB) ─────────────────────────────
    thru_actual_gb = ingress.fillna(0) + egress.fillna(0)

    # Provisioned vs max throughput utilisation (file shares with prov_bw)
    thru_util_pct = pd.Series([float("nan")] * n, index=df.index)
    if not prov_bw.isna().all() and not thru_max_s.isna().all():
        thru_util_pct = (prov_bw / thru_max_s.replace(0, float("nan"))) * 100

    # ── IOPS totals / headroom ────────────────────────────────────────────────
    total_actual_iops     = iops_est.sum(skipna=True)
    total_possible_iops   = iops_max_s.sum(skipna=True)
    headroom_iops         = total_possible_iops - total_actual_iops
    overall_iops_util_pct = (total_actual_iops / total_possible_iops * 100) \
                            if total_possible_iops > 0 else 0.0

    # ── IOPS classification ───────────────────────────────────────────────────
    iops_valid = iops_est.notna() & (iops_est > 0)
    iops_critical  = df[iops_valid & (util_pct >= 90)]
    iops_warning   = df[iops_valid & (util_pct >= 70) & (util_pct < 90)]
    iops_healthy   = df[iops_valid & (util_pct < 70)]
    iops_high      = df[iops_valid & (iops_est > 1000)].sort_values(
                        by=C_IOPS_EST, ascending=False)
    iops_low       = df[iops_valid].sort_values(
                        by=C_IOPS_EST).head(10)

    # ── Capacity metrics ──────────────────────────────────────────────────────
    total_used_gb       = used.sum(skipna=True)
    total_alloc_gb      = alloc.sum(skipna=True) if not alloc.isna().all() else 0
    wasted_gb           = max(total_alloc_gb - total_used_gb, 0)
    total_blob_cap_gb   = blob_cap.sum(skipna=True)
    total_file_cap_gb   = file_cap.sum(skipna=True)
    total_queue_cap_gb  = queue_cap.sum(skipna=True)
    total_table_cap_gb  = table_cap.sum(skipna=True)
    total_index_cap_gb  = index_cap.sum(skipna=True)

    # Top/bottom capacity
    used_valid = df[used.notna() & (used > 0)]
    top20_cap  = used_valid.nlargest(20, C_USED)   if C_USED else pd.DataFrame()
    bot20_cap  = used_valid.nsmallest(20, C_USED)  if C_USED else pd.DataFrame()

    # Over/under utilised capacity
    cap_over   = df[cap_util_pct >= 90]  if not cap_util_pct.isna().all() else pd.DataFrame()
    cap_under  = df[(cap_util_pct > 0) & (cap_util_pct < 20)] \
                 if not cap_util_pct.isna().all() else pd.DataFrame()

    # ── Throughput metrics ────────────────────────────────────────────────────
    total_ingress_gb    = ingress.sum(skipna=True)
    total_egress_gb     = egress.sum(skipna=True)
    total_thru_gb       = total_ingress_gb + total_egress_gb
    avg_ingress         = ingress[ingress > 0].mean() if (ingress > 0).any() else 0
    avg_egress          = egress[egress > 0].mean()   if (egress > 0).any()  else 0

    top10_ingress       = df[ingress > 0].nlargest(10, C_INGRESS) \
                          if C_INGRESS else pd.DataFrame()
    top10_egress        = df[egress > 0].nlargest(10, C_EGRESS)   \
                          if C_EGRESS  else pd.DataFrame()

    # ── Latency ───────────────────────────────────────────────────────────────
    avg_e2e  = e2e[e2e > 0].mean()    if (e2e > 0).any()    else 0
    avg_srv  = srv[srv > 0].mean()    if (srv > 0).any()     else 0
    avg_fe2e = file_e2e[file_e2e > 0].mean() if (file_e2e > 0).any() else 0
    avg_fsrv = file_srv[file_srv > 0].mean() if (file_srv > 0).any() else 0

    lat_hi_e2e  = df[e2e   > 500].sort_values(by=C_E2E,      ascending=False) \
                  if C_E2E      else pd.DataFrame()
    lat_hi_srv  = df[srv   > 500].sort_values(by=C_SRV,      ascending=False) \
                  if C_SRV      else pd.DataFrame()
    lat_hi_fsrv = df[file_srv > 500].sort_values(by=C_FILE_SRV, ascending=False) \
                  if C_FILE_SRV else pd.DataFrame()
    lat_lo_srv  = df[srv > 0].nsmallest(10, C_SRV)         if C_SRV      else pd.DataFrame()
    lat_lo_fsrv = df[file_srv > 0].nsmallest(10, C_FILE_SRV) if C_FILE_SRV else pd.DataFrame()

    # ── Availability ──────────────────────────────────────────────────────────
    avg_avail     = avail[avail > 0].mean() if (avail > 0).any() else 0
    low_avail     = df[avail < 99.9]        if not avail.isna().all() else pd.DataFrame()

    # ── Transactions ──────────────────────────────────────────────────────────
    total_tx      = tx.sum(skipna=True)
    top10_tx      = df[tx > 0].nlargest(10, C_TX) if C_TX else pd.DataFrame()

    # ── SKU breakdown ─────────────────────────────────────────────────────────
    sku_groups = {}
    if C_SKU:
        for sku, grp in df.groupby(C_SKU):
            sku_groups[str(sku)] = {
                "count": len(grp),
                "used_gb": _col(grp, C_USED).sum(skipna=True) if C_USED else 0,
            }
        sku_groups = dict(sorted(sku_groups.items(),
                                 key=lambda x: x[1]["used_gb"], reverse=True))

    # ── SKU IOPS totals ────────────────────────────────────────────────────────
    sku_iops = {}
    if C_SKU and C_IOPS_EST:
        for sku, grp in df.groupby(C_SKU):
            ai = _col(grp, C_IOPS_EST).sum(skipna=True)
            pi = _col(grp, C_IOPS_MAX).sum(skipna=True) if C_IOPS_MAX else 0
            sku_iops[str(sku)] = {"actual": ai, "possible": pi,
                                   "count": len(grp)}

    # ── Location breakdown ────────────────────────────────────────────────────
    loc_groups = {}
    if C_LOC:
        for loc, grp in df.groupby(C_LOC):
            loc_groups[str(loc)] = {
                "count": len(grp),
                "used_gb": _col(grp, C_USED).sum(skipna=True) if C_USED else 0,
                "iops":    _col(grp, C_IOPS_EST).sum(skipna=True) if C_IOPS_EST else 0,
            }
        loc_groups = dict(sorted(loc_groups.items(),
                                  key=lambda x: x[1]["used_gb"], reverse=True))

    # ── Security summary ──────────────────────────────────────────────────────
    avg_sec_score  = sec_score[sec_score > 0].mean() if (sec_score > 0).any() else 0
    n_private_net  = int((pe_count > 0).sum())        if C_PE_COUNT else 0
    n_public_net   = int((pe_count == 0).sum())       if C_PE_COUNT else 0

    https_bad = 0
    tls_bad   = 0
    pubblob   = 0
    sharedkey = 0
    pubnet    = 0
    if C_HTTPS:
        https_bad = int((df[C_HTTPS].astype(str).str.lower() != "true").sum())
    if C_TLS:
        tls_bad   = int((df[C_TLS].astype(str).str.upper() != "TLS1_2").sum())
    if C_PUB_BLOB:
        pubblob   = int((df[C_PUB_BLOB].astype(str).str.lower() == "true").sum())
    if C_SHARED_KEY:
        sharedkey = int((df[C_SHARED_KEY].astype(str).str.lower() == "true").sum())
    if C_PUB_NET:
        pubnet    = int((df[C_PUB_NET].astype(str).str.lower() == "enabled").sum())

    # ── Blob object counts ────────────────────────────────────────────────────
    total_blobs       = blob_cnt.sum(skipna=True)
    total_containers  = cont_cnt.sum(skipna=True)
    total_file_shares = file_cnt.sum(skipna=True)
    total_queues      = queue_cnt.sum(skipna=True)
    total_queue_msgs  = queue_msg.sum(skipna=True)
    total_tables      = table_cnt.sum(skipna=True)

    # ── Under-provisioned file shares ─────────────────────────────────────────
    # Provisioned IOPS < actual IOPS → risk of throttling
    throttle_risk = pd.DataFrame()
    if C_PROV_IOPS and C_IOPS_EST:
        mask = (prov_iops > 0) & (iops_est > 0) & (iops_est > prov_iops)
        throttle_risk = df[mask].sort_values(by=C_IOPS_EST, ascending=False)

    # ── Idle accounts (0 transactions AND 0 used capacity) ───────────────────
    idle_mask = (tx.fillna(0) == 0) & (used.fillna(0) == 0)
    idle_accts = df[idle_mask]

    # ── Geo-replication status ────────────────────────────────────────────────
    geo_issues = pd.DataFrame()
    if C_GEO_STS:
        geo_issues = df[df[C_GEO_STS].astype(str).str.lower()
                        .isin(["unhealthy", "unavailable", "degraded"])]

    return {
        # scalars
        "n": n,
        "total_used_gb": total_used_gb,
        "total_alloc_gb": total_alloc_gb,
        "wasted_gb": wasted_gb,
        "total_blob_cap_gb": total_blob_cap_gb,
        "total_file_cap_gb": total_file_cap_gb,
        "total_queue_cap_gb": total_queue_cap_gb,
        "total_table_cap_gb": total_table_cap_gb,
        "total_index_cap_gb": total_index_cap_gb,
        "total_actual_iops": total_actual_iops,
        "total_possible_iops": total_possible_iops,
        "headroom_iops": headroom_iops,
        "overall_iops_util_pct": overall_iops_util_pct,
        "total_ingress_gb": total_ingress_gb,
        "total_egress_gb": total_egress_gb,
        "total_thru_gb": total_thru_gb,
        "avg_ingress": avg_ingress,
        "avg_egress": avg_egress,
        "avg_e2e": avg_e2e,
        "avg_srv": avg_srv,
        "avg_fe2e": avg_fe2e,
        "avg_fsrv": avg_fsrv,
        "avg_avail": avg_avail,
        "total_tx": total_tx,
        "avg_sec_score": avg_sec_score,
        "n_private_net": n_private_net,
        "n_public_net": n_public_net,
        "https_bad": https_bad,
        "tls_bad": tls_bad,
        "pubblob": pubblob,
        "sharedkey": sharedkey,
        "pubnet": pubnet,
        "total_blobs": total_blobs,
        "total_containers": total_containers,
        "total_file_shares": total_file_shares,
        "total_queues": total_queues,
        "total_queue_msgs": total_queue_msgs,
        "total_tables": total_tables,
        # dataframes
        "df": df,
        "iops_critical": iops_critical,
        "iops_warning": iops_warning,
        "iops_healthy": iops_healthy,
        "iops_high": iops_high,
        "iops_low": iops_low,
        "top20_cap": top20_cap,
        "bot20_cap": bot20_cap,
        "cap_over": cap_over,
        "cap_under": cap_under,
        "top10_ingress": top10_ingress,
        "top10_egress": top10_egress,
        "lat_hi_e2e": lat_hi_e2e,
        "lat_hi_srv": lat_hi_srv,
        "lat_hi_fsrv": lat_hi_fsrv,
        "lat_lo_srv": lat_lo_srv,
        "lat_lo_fsrv": lat_lo_fsrv,
        "low_avail": low_avail,
        "top10_tx": top10_tx,
        "sku_groups": sku_groups,
        "sku_iops": sku_iops,
        "loc_groups": loc_groups,
        "throttle_risk": throttle_risk,
        "idle_accts": idle_accts,
        "geo_issues": geo_issues,
        # column handles needed in writers
        "C": {
            "NAME": C_NAME, "SKU": C_SKU, "KIND": C_KIND, "LOC": C_LOC,
            "RG": C_RG, "USED": C_USED, "ALLOC": C_ALLOC,
            "AVAIL": C_AVAIL, "E2E": C_E2E, "SRV": C_SRV,
            "FILE_SRV": C_FILE_SRV, "TX": C_TX,
            "INGRESS": C_INGRESS, "EGRESS": C_EGRESS,
            "IOPS_EST": C_IOPS_EST, "IOPS_MAX": C_IOPS_MAX,
            "IOPS_PCT": C_IOPS_PCT, "GEO_STS": C_GEO_STS,
            "PE_COUNT": C_PE_COUNT, "PE_NAMES": C_PE_NAMES,
            "SEC_SCORE": C_SEC_SCORE, "SEC_FIND": C_SEC_FIND,
            "PROV_IOPS": C_PROV_IOPS, "PROV_BW": C_PROV_BW,
            "THRU_MAX": C_THRU_MAX, "BLOB_CNT": C_BLOB_CNT,
            "CONT_CNT": C_CONT_CNT, "FILE_CNT": C_FILE_CNT,
        },
    }


# ══════════════════════════════════════════════════════════════════════════════
#  TEXT REPORT
# ══════════════════════════════════════════════════════════════════════════════

SEP  = "=" * 72
DASH = "-" * 72

def _pct(v) -> str:
    if v != v or v == "":   # NaN check
        return "N/A"
    return f"{float(v):.2f}%"

def _gb(v) -> str:
    try:
        return f"{float(v):>15,.2f} GB"
    except (TypeError, ValueError):
        return "        N/A"

def _iops(v) -> str:
    try:
        return f"{int(float(v)):>12,} IOPS"
    except (TypeError, ValueError):
        return "       N/A"

def _ms(v) -> str:
    try:
        return f"{float(v):.2f} ms"
    except (TypeError, ValueError):
        return "N/A"

def _name(row, C: dict, width: int = 40) -> str:
    n = str(row[C["NAME"]]) if C["NAME"] else "?"
    return n.ljust(width)


def write_txt(r: dict, input_path: str, out_path: str):
    C   = r["C"]
    now = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    lines = []
    A = lines.append

    def section(title):
        A(DASH)
        A(f"  {title}")
        A(DASH)

    A(SEP)
    A("  AZURE STORAGE IOPS & PERFORMANCE REPORT — COMPLETE SUMMARY")
    A(SEP)
    A(f"  Generated At   : {now}")
    A(f"  Source         : {input_path}")
    A("")

    # ── OVERVIEW ─────────────────────────────────────────────────────────────
    section("OVERVIEW")
    A(f"  Total Storage Accounts    : {r['n']:,}")
    A(f"  Total Used Capacity       : {r['total_used_gb']:>18,.2f} GB")
    if r['total_alloc_gb'] > 0:
        A(f"  Total Allocated Capacity  : {r['total_alloc_gb']:>18,.2f} GB")
        A(f"  Wasted / Unallocated      : {r['wasted_gb']:>18,.2f} GB")
    A(f"  Avg Availability          : {r['avg_avail']:.3f}%")
    A(f"  Avg E2E Latency           : {r['avg_e2e']:.2f} ms")
    A(f"  Avg Server Latency        : {r['avg_srv']:.2f} ms")
    A(f"  Total Transactions        : {r['total_tx']:,.0f}")
    A(f"  Total Ingress             : {r['total_ingress_gb']:>18,.2f} GB")
    A(f"  Total Egress              : {r['total_egress_gb']:>18,.2f} GB")
    A(f"  Total Data Transfer       : {r['total_thru_gb']:>18,.2f} GB")
    A("")

    # ── IOPS SUMMARY ─────────────────────────────────────────────────────────
    section("IOPS SUMMARY — TOTAL / ACTUAL / HEADROOM")
    A(f"  Total Possible IOPS (SKU limit, all accounts)  : {r['total_possible_iops']:>15,.0f}")
    A(f"  Total Actual  IOPS (estimated from Transactions): {r['total_actual_iops']:>15,.0f}")
    A(f"  IOPS Headroom (unused)                         : {r['headroom_iops']:>15,.0f}")
    A(f"  Overall IOPS Utilisation                       : {r['overall_iops_util_pct']:>14.2f}%")
    A("")
    A(f"  Accounts — Critical IOPS (>= 90% of SKU limit) : {len(r['iops_critical']):>5,}")
    A(f"  Accounts — Warning  IOPS (70–89%)              : {len(r['iops_warning']):>5,}")
    A(f"  Accounts — Healthy  IOPS (<  70%)              : {len(r['iops_healthy']):>5,}")
    A(f"  Accounts — Throttle Risk (actual > provisioned) : {len(r['throttle_risk']):>5,}")
    A("")

    # ── THROUGHPUT SUMMARY ────────────────────────────────────────────────────
    section("THROUGHPUT SUMMARY")
    A(f"  Total Ingress                : {r['total_ingress_gb']:>15,.2f} GB")
    A(f"  Total Egress                 : {r['total_egress_gb']:>15,.2f} GB")
    A(f"  Combined Throughput          : {r['total_thru_gb']:>15,.2f} GB")
    A(f"  Avg Ingress (active accounts): {r['avg_ingress']:>15,.4f} GB")
    A(f"  Avg Egress  (active accounts): {r['avg_egress']:>15,.4f} GB")
    A("")

    # ── SKU BREAKDOWN ─────────────────────────────────────────────────────────
    section("SKU / REPLICATION BREAKDOWN")
    for sku, g in r["sku_groups"].items():
        A(f"  {sku:<35} : {g['count']:>5,} accounts, {g['used_gb']:>16,.2f} GB")
    A("")

    # ── SKU IOPS ──────────────────────────────────────────────────────────────
    if r["sku_iops"]:
        section("IOPS BY SKU — Actual vs Possible")
        hdr = f"  {'SKU':<35}  {'Accounts':>8}  {'Actual IOPS':>14}  {'Possible IOPS':>14}  {'Util%':>7}"
        A(hdr)
        A("  " + "-" * 68)
        for sku, g in sorted(r["sku_iops"].items(),
                              key=lambda x: x[1]["actual"], reverse=True):
            pct = (g["actual"] / g["possible"] * 100) if g["possible"] > 0 else 0
            A(f"  {sku:<35}  {g['count']:>8,}  {g['actual']:>14,.0f}  "
              f"{g['possible']:>14,.0f}  {pct:>6.2f}%")
        A("")

    # ── LOCATION BREAKDOWN ────────────────────────────────────────────────────
    if r["loc_groups"]:
        section("LOCATION BREAKDOWN (top 20 by capacity)")
        for loc, g in list(r["loc_groups"].items())[:20]:
            A(f"  {loc:<30} : {g['count']:>5,} accounts, "
              f"{g['used_gb']:>14,.2f} GB,  IOPS {g['iops']:>12,.0f}")
        A("")

    # ── CAPACITY TOP/BOTTOM ───────────────────────────────────────────────────
    section("TOP 20 BY USED CAPACITY")
    for _, row in r["top20_cap"].iterrows():
        used  = float(row[C["USED"]]) if C["USED"] else 0
        alloc = float(row[C["ALLOC"]]) if C["ALLOC"] and pd.notna(row.get(C["ALLOC"], float("nan"))) else 0
        upct  = (used / alloc * 100) if alloc > 0 else float("nan")
        a_str = f"  Allocated: {alloc:>14,.2f} GB" if alloc > 0 else ""
        u_str = f"  Util: {upct:.2f}%"             if alloc > 0 else ""
        A(f"  {_name(row, C)}  Used: {used:>14,.2f} GB{a_str}{u_str}")
    A("")

    section("BOTTOM 20 BY USED CAPACITY (non-zero)")
    for _, row in r["bot20_cap"].iterrows():
        used  = float(row[C["USED"]]) if C["USED"] else 0
        alloc = float(row[C["ALLOC"]]) if C["ALLOC"] and pd.notna(row.get(C["ALLOC"], float("nan"))) else 0
        upct  = (used / alloc * 100) if alloc > 0 else float("nan")
        a_str = f"  Allocated: {alloc:>14,.2f} GB" if alloc > 0 else ""
        u_str = f"  Util: {upct:.2f}%" if alloc > 0 else ""
        A(f"  {_name(row, C)}  Used: {used:>14,.2f} GB{a_str}{u_str}")
    A("")

    # ── OVER-UTILISED ─────────────────────────────────────────────────────────
    ov = r["cap_over"]
    flag = "⚠ Capacity expansion needed" if len(ov) > 0 else ""
    section(f"OVER-UTILISED CAPACITY (>= 90%)  |  {len(ov)} accounts  {flag}")
    if len(ov) == 0:
        A("  None — all accounts below 90% capacity utilisation")
    else:
        for _, row in ov.sort_values(by=C["USED"], ascending=False).iterrows():
            used  = float(row[C["USED"]]) if C["USED"] else 0
            alloc = float(row[C["ALLOC"]]) if C["ALLOC"] else 0
            upct  = (used / alloc * 100) if alloc > 0 else float("nan")
            A(f"  {_name(row, C)}  Used: {used:>14,.2f} GB  "
              f"Allocated: {alloc:>14,.2f} GB  Util: {_pct(upct)}")
    A("")

    # ── UNDER-UTILISED ────────────────────────────────────────────────────────
    un = r["cap_under"]
    section(f"UNDER-UTILISED CAPACITY (< 20%)  |  {len(un)} accounts")
    if len(un) == 0:
        A("  None")
    else:
        for _, row in un.sort_values(by=C["USED"]).iterrows():
            used  = float(row[C["USED"]]) if C["USED"] else 0
            alloc = float(row[C["ALLOC"]]) if C["ALLOC"] else 0
            upct  = (used / alloc * 100) if alloc > 0 else float("nan")
            A(f"  {_name(row, C)}  Used: {used:>14,.2f} GB  "
              f"Allocated: {alloc:>14,.2f} GB  Util: {_pct(upct)}")
    A("")

    # ── SERVICE-LEVEL CAPACITY ────────────────────────────────────────────────
    section("SERVICE-LEVEL CAPACITY BREAKDOWN")
    A(f"  Blob  Capacity  : {r['total_blob_cap_gb']:>18,.2f} GB")
    A(f"  File  Capacity  : {r['total_file_cap_gb']:>18,.2f} GB")
    A(f"  Queue Capacity  : {r['total_queue_cap_gb']:>18,.2f} GB")
    A(f"  Table Capacity  : {r['total_table_cap_gb']:>18,.2f} GB")
    A(f"  Index Capacity  : {r['total_index_cap_gb']:>18,.2f} GB")
    A(f"  Total Blobs          : {r['total_blobs']:>18,.0f}")
    A(f"  Total Containers     : {r['total_containers']:>18,.0f}")
    A(f"  Total File Shares    : {r['total_file_shares']:>18,.0f}")
    A(f"  Total Queues         : {r['total_queues']:>18,.0f}")
    A(f"  Total Queue Messages : {r['total_queue_msgs']:>18,.0f}")
    A(f"  Total Tables         : {r['total_tables']:>18,.0f}")
    A("")

    # ── HIGH IOPS ─────────────────────────────────────────────────────────────
    hi = r["iops_high"]
    section(f"HIGH IOPS ACCOUNTS — EstimatedIOPS > 1,000  |  {len(hi)} accounts")
    if len(hi) == 0:
        A("  None")
    else:
        for _, row in hi.iterrows():
            iops  = float(row[C["IOPS_EST"]]) if C["IOPS_EST"] else 0
            imax  = float(row[C["IOPS_MAX"]]) if C["IOPS_MAX"] and pd.notna(row.get(C["IOPS_MAX"], float("nan"))) else 0
            upct  = (iops / imax * 100) if imax > 0 else float("nan")
            u_str = f"  Util: {upct:.1f}%" if imax > 0 else ""
            A(f"  {_name(row, C)}  {iops:>12,.0f} IOPS  Max: {imax:>10,.0f}{u_str}")
    A("")

    # ── LOW IOPS ──────────────────────────────────────────────────────────────
    section("LOW IOPS ACCOUNTS — Bottom 10 (non-zero)")
    lo = r["iops_low"]
    if len(lo) == 0:
        A("  None")
    else:
        for _, row in lo.iterrows():
            iops = float(row[C["IOPS_EST"]]) if C["IOPS_EST"] else 0
            A(f"  {_name(row, C)}  {iops:>12,.0f} IOPS")
    A("")

    # ── CRITICAL / WARNING IOPS ───────────────────────────────────────────────
    section(f"CRITICAL IOPS ACCOUNTS (>= 90% SKU limit)  |  {len(r['iops_critical'])} accounts  ⚠")
    if len(r["iops_critical"]) == 0:
        A("  None — no accounts at critical IOPS utilisation")
    else:
        for _, row in r["iops_critical"].sort_values(
                by=C["IOPS_PCT"] or C["IOPS_EST"], ascending=False).iterrows():
            iops = float(row[C["IOPS_EST"]]) if C["IOPS_EST"] else 0
            pct  = float(row[C["IOPS_PCT"]]) if C["IOPS_PCT"] and pd.notna(row.get(C["IOPS_PCT"], float("nan"))) else 0
            A(f"  {_name(row, C)}  {iops:>12,.0f} IOPS  Util: {pct:.1f}%  ⚠ CRITICAL")
    A("")

    section(f"WARNING IOPS ACCOUNTS (70–89% SKU limit)  |  {len(r['iops_warning'])} accounts")
    if len(r["iops_warning"]) == 0:
        A("  None")
    else:
        for _, row in r["iops_warning"].sort_values(
                by=C["IOPS_PCT"] or C["IOPS_EST"], ascending=False).iterrows():
            iops = float(row[C["IOPS_EST"]]) if C["IOPS_EST"] else 0
            pct  = float(row[C["IOPS_PCT"]]) if C["IOPS_PCT"] and pd.notna(row.get(C["IOPS_PCT"], float("nan"))) else 0
            A(f"  {_name(row, C)}  {iops:>12,.0f} IOPS  Util: {pct:.1f}%  ⚡ WARNING")
    A("")

    # ── THROTTLE RISK ─────────────────────────────────────────────────────────
    tr = r["throttle_risk"]
    section(f"THROTTLE RISK — Actual IOPS > Provisioned IOPS  |  {len(tr)} accounts")
    if len(tr) == 0:
        A("  None — all provisioned IOPS meet or exceed actual demand")
    else:
        for _, row in tr.iterrows():
            iops  = float(row[C["IOPS_EST"]]) if C["IOPS_EST"] else 0
            prov  = float(row[C["PROV_IOPS"]]) if C["PROV_IOPS"] and pd.notna(row.get(C["PROV_IOPS"], float("nan"))) else 0
            A(f"  {_name(row, C)}  Actual {iops:>10,.0f} IOPS  Provisioned {prov:>10,.0f} IOPS  ⚠ RISK")
    A("")

    # ── THROUGHPUT TOP 10 ─────────────────────────────────────────────────────
    section("TOP 10 BY INGRESS")
    if len(r["top10_ingress"]) == 0:
        A("  No ingress data available")
    else:
        for _, row in r["top10_ingress"].iterrows():
            v = float(row[C["INGRESS"]]) if C["INGRESS"] else 0
            A(f"  {_name(row, C)}  Ingress: {v:>12,.4f} GB")
    A("")

    section("TOP 10 BY EGRESS")
    if len(r["top10_egress"]) == 0:
        A("  No egress data available")
    else:
        for _, row in r["top10_egress"].iterrows():
            v = float(row[C["EGRESS"]]) if C["EGRESS"] else 0
            A(f"  {_name(row, C)}  Egress:  {v:>12,.4f} GB")
    A("")

    # ── TOP 10 TRANSACTIONS ───────────────────────────────────────────────────
    section("TOP 10 BY TRANSACTIONS")
    if len(r["top10_tx"]) == 0:
        A("  No transaction data available")
    else:
        for _, row in r["top10_tx"].iterrows():
            v = float(row[C["TX"]]) if C["TX"] else 0
            A(f"  {_name(row, C)}  {v:>15,.0f} transactions")
    A("")

    # ── LATENCY ───────────────────────────────────────────────────────────────
    section(f"HIGH E2E LATENCY — SuccessE2ELatency > 500 ms  |  {len(r['lat_hi_e2e'])} accounts")
    if len(r["lat_hi_e2e"]) == 0:
        A("  None — no accounts exceed 500 ms E2E latency")
    else:
        for _, row in r["lat_hi_e2e"].iterrows():
            v = float(row[C["E2E"]]) if C["E2E"] else 0
            A(f"  {_name(row, C)}  {_ms(v)}")
    A("")

    section(f"HIGH SERVER LATENCY — SuccessServerLatency > 500 ms  |  {len(r['lat_hi_srv'])} accounts")
    if len(r["lat_hi_srv"]) == 0:
        A("  None — no accounts exceed 500 ms server latency")
    else:
        for _, row in r["lat_hi_srv"].iterrows():
            v = float(row[C["SRV"]]) if C["SRV"] else 0
            A(f"  {_name(row, C)}  {_ms(v)}")
    A("")

    section("LOW SERVER LATENCY — Bottom 10 (non-zero)")
    if len(r["lat_lo_srv"]) == 0:
        A("  No server latency data available")
    else:
        for _, row in r["lat_lo_srv"].iterrows():
            v = float(row[C["SRV"]]) if C["SRV"] else 0
            A(f"  {_name(row, C)}  {_ms(v)}")
    A("")

    section(f"HIGH FILE SERVER LATENCY — FileSuccessServerLatency > 500 ms  |  {len(r['lat_hi_fsrv'])} accounts")
    if len(r["lat_hi_fsrv"]) == 0:
        A("  None — no file server accounts exceed threshold")
    else:
        for _, row in r["lat_hi_fsrv"].iterrows():
            v = float(row[C["FILE_SRV"]]) if C["FILE_SRV"] else 0
            A(f"  {_name(row, C)}  {_ms(v)}")
    A("")

    section("LOW FILE SERVER LATENCY — Bottom 10 (non-zero)")
    if len(r["lat_lo_fsrv"]) == 0:
        A("  No file server latency data available")
    else:
        for _, row in r["lat_lo_fsrv"].iterrows():
            v = float(row[C["FILE_SRV"]]) if C["FILE_SRV"] else 0
            A(f"  {_name(row, C)}  {_ms(v)}")
    A("")

    # ── AVAILABILITY ──────────────────────────────────────────────────────────
    section(f"LOW AVAILABILITY (< 99.9%)  |  {len(r['low_avail'])} accounts")
    if len(r["low_avail"]) == 0:
        A("  None — all accounts at 99.9%+ availability")
    else:
        for _, row in r["low_avail"].sort_values(by=C["AVAIL"]).iterrows():
            v = float(row[C["AVAIL"]]) if C["AVAIL"] else 0
            A(f"  {_name(row, C)}  Availability: {v:.3f}%  ⚠")
    A("")

    # ── IDLE ACCOUNTS ─────────────────────────────────────────────────────────
    id_ = r["idle_accts"]
    section(f"IDLE ACCOUNTS (0 transactions & 0 used capacity)  |  {len(id_)} accounts")
    if len(id_) == 0:
        A("  None")
    else:
        for _, row in id_.iterrows():
            nm = str(row[C["NAME"]]) if C["NAME"] else "?"
            sk = str(row[C["SKU"]])  if C["SKU"]  else ""
            A(f"  {nm.ljust(42)} SKU: {sk}")
    A("")

    # ── GEO REPLICATION ISSUES ────────────────────────────────────────────────
    geo = r["geo_issues"]
    section(f"GEO-REPLICATION ISSUES  |  {len(geo)} accounts")
    if len(geo) == 0:
        A("  None — all geo-replicated accounts healthy")
    else:
        for _, row in geo.iterrows():
            nm  = str(row[C["NAME"]])    if C["NAME"]    else "?"
            sts = str(row[C["GEO_STS"]]) if C["GEO_STS"] else "?"
            A(f"  {nm.ljust(42)} Geo Status: {sts}  ⚠")
    A("")

    # ── SECURITY SUMMARY ──────────────────────────────────────────────────────
    section("SECURITY POSTURE SUMMARY")
    A(f"  Avg Security Score (out of 10)     : {r['avg_sec_score']:.1f}")
    A(f"  Accounts with Private Endpoints    : {r['n_private_net']:,}")
    A(f"  Accounts without Private Endpoints : {r['n_public_net']:,}")
    A(f"  Accounts — HTTPS not enforced      : {r['https_bad']:,}  {'⚠' if r['https_bad'] else '✓'}")
    A(f"  Accounts — TLS below 1.2           : {r['tls_bad']:,}  {'⚠' if r['tls_bad'] else '✓'}")
    A(f"  Accounts — Blob public access ON   : {r['pubblob']:,}  {'⚠' if r['pubblob'] else '✓'}")
    A(f"  Accounts — Shared key access ON    : {r['sharedkey']:,}  {'⚠' if r['sharedkey'] else '✓'}")
    A(f"  Accounts — Public network enabled  : {r['pubnet']:,}  {'⚠' if r['pubnet'] else '✓'}")
    A("")

    # ── FOOTER ────────────────────────────────────────────────────────────────
    A(SEP)
    A(f"  Source : {input_path}")
    A(f"  Output : {out_path}")
    A(SEP)

    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(f"[TXT] Written → {out_path}")


# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL REPORT
# ══════════════════════════════════════════════════════════════════════════════

# Colour palette
CLR = {
    "header_dark":  "1F3864",   # dark navy
    "header_mid":   "2E75B6",   # blue
    "header_light": "BDD7EE",   # light blue
    "header_green": "375623",
    "header_warn":  "C00000",
    "header_amber": "E26B0A",
    "row_alt":      "EBF3FB",
    "row_white":    "FFFFFF",
    "critical":     "FF0000",
    "warning":      "FFC000",
    "healthy":      "92D050",
    "font_white":   "FFFFFF",
    "font_dark":    "1F2937",
}

def _hdr_style(ws, row, col, text, bg="header_dark", bold=True, font_color="font_white"):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font      = Font(bold=bold, color=CLR[font_color], name="Arial", size=10)
    cell.fill      = PatternFill("solid", start_color=CLR[bg])
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return cell

def _thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _apply_table_style(ws, data_rows, n_cols, start_row=2):
    """Zebra-stripe rows and add thin borders."""
    for r in range(start_row, start_row + data_rows):
        bg = CLR["row_alt"] if r % 2 == 0 else CLR["row_white"]
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            if not cell.fill or cell.fill.fill_type in (None, "none"):
                cell.fill = PatternFill("solid", start_color=bg)
            cell.border    = _thin_border()
            cell.alignment = Alignment(vertical="center")
            cell.font      = Font(name="Arial", size=9)

def _freeze(ws, cell="A2"):
    ws.freeze_panes = cell

def _autofit(ws, extra=2):
    for col in ws.columns:
        max_len = max((len(str(c.value)) for c in col if c.value), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + extra, 60)


def write_xlsx(r: dict, input_path: str, out_path: str):
    C  = r["C"]
    df = r["df"]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # remove default sheet

    now = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    # ── helper: write a simple 2-col summary table ────────────────────────────
    def kv_sheet(name, rows, header_color="header_dark"):
        ws = wb.create_sheet(name)
        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 28
        _hdr_style(ws, 1, 1, "Metric",  bg=header_color)
        _hdr_style(ws, 1, 2, "Value",   bg=header_color)
        for i, (k, v) in enumerate(rows, start=2):
            ws.cell(row=i, column=1, value=k).font  = Font(name="Arial", size=9, bold=True)
            ws.cell(row=i, column=2, value=v).font  = Font(name="Arial", size=9)
            ws.cell(row=i, column=1).border = _thin_border()
            ws.cell(row=i, column=2).border = _thin_border()
            bg = CLR["row_alt"] if i % 2 == 0 else CLR["row_white"]
            ws.cell(row=i, column=1).fill = PatternFill("solid", start_color=bg)
            ws.cell(row=i, column=2).fill = PatternFill("solid", start_color=bg)
        _freeze(ws)
        return ws

    # ── helper: write a DataFrame to a sheet ─────────────────────────────────
    def df_sheet(name, data: pd.DataFrame, cols: list[str] | None = None,
                 color="header_mid", max_rows=500):
        ws = wb.create_sheet(name)
        if data.empty:
            ws.cell(1, 1, "No data").font = Font(name="Arial", italic=True)
            return ws
        if cols:
            available = [c for c in cols if c in data.columns]
            data = data[available] if available else data
        data = data.head(max_rows)
        for ci, col_name in enumerate(data.columns, start=1):
            _hdr_style(ws, 1, ci, col_name, bg=color)
        for ri, (_, row) in enumerate(data.iterrows(), start=2):
            for ci, val in enumerate(row, start=1):
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.font = Font(name="Arial", size=9)
        _apply_table_style(ws, len(data), len(data.columns))
        _freeze(ws)
        _autofit(ws)
        return ws

    # ─────────────────────────────────────────────────────────────────────────
    #  1. SUMMARY sheet
    # ─────────────────────────────────────────────────────────────────────────
    kv_sheet("📊 Summary", [
        ("Generated At",                 now),
        ("Source File",                  input_path),
        ("", ""),
        ("── OVERVIEW ──",              ""),
        ("Total Storage Accounts",       r["n"]),
        ("Total Used Capacity (GB)",     round(r["total_used_gb"], 2)),
        ("Total Allocated Capacity (GB)",round(r["total_alloc_gb"], 2)),
        ("Wasted / Unallocated (GB)",    round(r["wasted_gb"], 2)),
        ("Avg Availability (%)",         round(r["avg_avail"], 3)),
        ("Avg E2E Latency (ms)",         round(r["avg_e2e"], 2)),
        ("Avg Server Latency (ms)",      round(r["avg_srv"], 2)),
        ("Total Transactions",           round(r["total_tx"], 0)),
        ("Total Ingress (GB)",           round(r["total_ingress_gb"], 4)),
        ("Total Egress (GB)",            round(r["total_egress_gb"], 4)),
        ("Total Transfer (GB)",          round(r["total_thru_gb"], 4)),
        ("", ""),
        ("── IOPS ──",                   ""),
        ("Total Possible IOPS",          round(r["total_possible_iops"], 0)),
        ("Total Actual IOPS",            round(r["total_actual_iops"], 0)),
        ("IOPS Headroom (unused)",       round(r["headroom_iops"], 0)),
        ("Overall IOPS Utilisation (%)", round(r["overall_iops_util_pct"], 2)),
        ("Accounts — Critical IOPS",     len(r["iops_critical"])),
        ("Accounts — Warning IOPS",      len(r["iops_warning"])),
        ("Accounts — Healthy IOPS",      len(r["iops_healthy"])),
        ("Accounts — Throttle Risk",     len(r["throttle_risk"])),
        ("", ""),
        ("── SERVICE CAPACITY ──",       ""),
        ("Blob Capacity (GB)",           round(r["total_blob_cap_gb"], 2)),
        ("File Capacity (GB)",           round(r["total_file_cap_gb"], 2)),
        ("Queue Capacity (GB)",          round(r["total_queue_cap_gb"], 2)),
        ("Table Capacity (GB)",          round(r["total_table_cap_gb"], 2)),
        ("Index Capacity (GB)",          round(r["total_index_cap_gb"], 2)),
        ("Total Blobs",                  round(r["total_blobs"], 0)),
        ("Total Containers",             round(r["total_containers"], 0)),
        ("Total File Shares",            round(r["total_file_shares"], 0)),
        ("Total Queues",                 round(r["total_queues"], 0)),
        ("Total Queue Messages",         round(r["total_queue_msgs"], 0)),
        ("Total Tables",                 round(r["total_tables"], 0)),
        ("", ""),
        ("── SECURITY ──",               ""),
        ("Avg Security Score (/ 10)",    round(r["avg_sec_score"], 1)),
        ("Accounts w/ Private Endpoints",r["n_private_net"]),
        ("Accounts w/o Private Endpoints",r["n_public_net"]),
        ("HTTPS Not Enforced",           r["https_bad"]),
        ("TLS Below 1.2",               r["tls_bad"]),
        ("Blob Public Access ON",        r["pubblob"]),
        ("Shared Key Access ON",         r["sharedkey"]),
        ("Public Network Enabled",       r["pubnet"]),
        ("Idle Accounts (0 tx, 0 cap)",  len(r["idle_accts"])),
        ("Geo-Replication Issues",       len(r["geo_issues"])),
    ])

    # ─────────────────────────────────────────────────────────────────────────
    #  2. IOPS Analysis sheet
    # ─────────────────────────────────────────────────────────────────────────
    if r["sku_iops"]:
        ws = wb.create_sheet("⚡ IOPS by SKU")
        headers = ["SKU", "Accounts", "Actual IOPS", "Possible IOPS",
                   "IOPS Util %", "Headroom IOPS"]
        for ci, h in enumerate(headers, 1):
            _hdr_style(ws, 1, ci, h, bg="header_dark")
        for ri, (sku, g) in enumerate(
                sorted(r["sku_iops"].items(), key=lambda x: x[1]["actual"], reverse=True),
                start=2):
            pct  = (g["actual"] / g["possible"] * 100) if g["possible"] > 0 else 0
            head = g["possible"] - g["actual"]
            vals = [sku, g["count"], round(g["actual"], 0),
                    round(g["possible"], 0), round(pct, 2), round(head, 0)]
            for ci, v in enumerate(vals, 1):
                cell = ws.cell(ri, ci, v)
                cell.font   = Font(name="Arial", size=9)
                cell.border = _thin_border()
            # colour the util cell
            util_cell = ws.cell(ri, 5)
            if pct >= 90:
                util_cell.fill = PatternFill("solid", start_color=CLR["critical"])
                util_cell.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
            elif pct >= 70:
                util_cell.fill = PatternFill("solid", start_color=CLR["warning"])
        _freeze(ws)
        _autofit(ws)

    # ─────────────────────────────────────────────────────────────────────────
    #  3. HIGH IOPS sheet
    # ─────────────────────────────────────────────────────────────────────────
    iops_cols = [c for c in [C["NAME"], C["SKU"], C["LOC"], C["RG"],
                              C["IOPS_EST"], C["IOPS_MAX"], C["IOPS_PCT"],
                              C["USED"], C["TX"]] if c]
    df_sheet("🔴 High IOPS", r["iops_high"],   cols=iops_cols, color="header_warn")
    df_sheet("🟡 Warning IOPS", r["iops_warning"], cols=iops_cols, color="header_amber")
    df_sheet("⚠ Throttle Risk", r["throttle_risk"],
             cols=[c for c in [C["NAME"], C["SKU"], C["IOPS_EST"], C["PROV_IOPS"]] if c],
             color="header_warn")

    # ─────────────────────────────────────────────────────────────────────────
    #  4. Capacity sheets
    # ─────────────────────────────────────────────────────────────────────────
    cap_cols = [c for c in [C["NAME"], C["SKU"], C["KIND"], C["LOC"], C["RG"],
                             C["USED"], C["ALLOC"]] if c]
    df_sheet("📦 Top Capacity", r["top20_cap"], cols=cap_cols, color="header_mid")
    df_sheet("📦 Over-Util Cap", r["cap_over"],  cols=cap_cols, color="header_warn")
    df_sheet("📦 Under-Util Cap",r["cap_under"], cols=cap_cols, color="header_amber")

    # ── SKU breakdown ─────────────────────────────────────────────────────────
    sku_rows = [(sku, g["count"], round(g["used_gb"], 2))
                for sku, g in r["sku_groups"].items()]
    ws_sku = wb.create_sheet("📋 SKU Breakdown")
    for ci, h in enumerate(["SKU", "Account Count", "Used GB"], 1):
        _hdr_style(ws_sku, 1, ci, h, bg="header_dark")
    for ri, (s, c, g) in enumerate(sku_rows, start=2):
        for ci, v in enumerate([s, c, g], 1):
            cell = ws_sku.cell(ri, ci, v)
            cell.font   = Font(name="Arial", size=9)
            cell.border = _thin_border()
    _autofit(ws_sku)

    # ── Location breakdown ────────────────────────────────────────────────────
    if r["loc_groups"]:
        ws_loc = wb.create_sheet("🌍 Location Breakdown")
        for ci, h in enumerate(["Location", "Accounts", "Used GB", "IOPS"], 1):
            _hdr_style(ws_loc, 1, ci, h, bg="header_dark")
        for ri, (loc, g) in enumerate(r["loc_groups"].items(), start=2):
            for ci, v in enumerate([loc, g["count"],
                                     round(g["used_gb"], 2),
                                     round(g["iops"], 0)], 1):
                cell = ws_loc.cell(ri, ci, v)
                cell.font   = Font(name="Arial", size=9)
                cell.border = _thin_border()
        _autofit(ws_loc)

    # ─────────────────────────────────────────────────────────────────────────
    #  5. Throughput sheets
    # ─────────────────────────────────────────────────────────────────────────
    thru_cols = [c for c in [C["NAME"], C["SKU"], C["LOC"],
                              C["INGRESS"], C["EGRESS"], C["TX"]] if c]
    df_sheet("📈 Top Ingress",  r["top10_ingress"], cols=thru_cols, color="header_mid")
    df_sheet("📈 Top Egress",   r["top10_egress"],  cols=thru_cols, color="header_mid")
    df_sheet("📈 Top Tx",       r["top10_tx"],       cols=thru_cols, color="header_mid")

    # ─────────────────────────────────────────────────────────────────────────
    #  6. Latency / availability sheets
    # ─────────────────────────────────────────────────────────────────────────
    lat_cols  = [c for c in [C["NAME"], C["SKU"], C["LOC"],
                              C["E2E"], C["SRV"], C["FILE_SRV"]] if c]
    avail_cols= [c for c in [C["NAME"], C["SKU"], C["LOC"], C["AVAIL"]] if c]
    df_sheet("⏱ High Latency",  r["lat_hi_e2e"],  cols=lat_cols, color="header_warn")
    df_sheet("⏱ Low Latency",   r["lat_lo_srv"],  cols=lat_cols, color="header_green")
    df_sheet("✅ Low Avail",     r["low_avail"],   cols=avail_cols, color="header_warn")

    # ─────────────────────────────────────────────────────────────────────────
    #  7. Security sheet
    # ─────────────────────────────────────────────────────────────────────────
    sec_cols = [c for c in [C["NAME"], C["SKU"], C["SEC_SCORE"], C["SEC_FIND"],
                             "HTTPSTrafficOnly", "MinimumTLSVersion",
                             "AllowBlobPublicAccess", "AllowSharedKeyAccess",
                             "PublicNetworkAccess", C["PE_COUNT"], C["PE_NAMES"]
                             ] if c and c in df.columns]
    df_sheet("🔒 Security", df, cols=sec_cols if sec_cols else None,
             color="header_dark", max_rows=1000)

    # ─────────────────────────────────────────────────────────────────────────
    #  8. Idle accounts
    # ─────────────────────────────────────────────────────────────────────────
    idle_cols = [c for c in [C["NAME"], C["SKU"], C["KIND"], C["LOC"],
                              C["RG"], C["USED"], C["TX"]] if c]
    df_sheet("💤 Idle Accounts", r["idle_accts"], cols=idle_cols, color="header_amber")

    # ─────────────────────────────────────────────────────────────────────────
    #  9. Geo issues
    # ─────────────────────────────────────────────────────────────────────────
    geo_cols = [c for c in [C["NAME"], C["SKU"], C["LOC"], C["GEO_STS"]] if c]
    df_sheet("🌐 Geo Issues", r["geo_issues"], cols=geo_cols, color="header_warn")

    # ─────────────────────────────────────────────────────────────────────────
    #  10. Full data (last tab)
    # ─────────────────────────────────────────────────────────────────────────
    df_sheet("📄 Full Data", df, color="header_mid", max_rows=5000)

    wb.save(out_path)
    print(f"[XLS] Written → {out_path}")


# ══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def main():
    p = argparse.ArgumentParser(
        description="Azure Storage IOPS & Performance Analyser",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    p.add_argument("--input", "-i", default="IOPS-Report.xlsx",
                   help="Input XLSX file (default: IOPS-Report.xlsx)")
    p.add_argument("--out-prefix", "-o", default=None,
                   help="Output path prefix (default: same directory as input)")
    args = p.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"[ERROR] File not found: {input_path}")
        sys.exit(1)

    prefix = Path(args.out_prefix) if args.out_prefix else input_path.parent / input_path.stem
    txt_out  = str(prefix) + "_summary.txt"
    xlsx_out = str(prefix) + "_summary.xlsx"

    print(f"[INFO] Loading   : {input_path}")
    sheets = load_xlsx(str(input_path))
    print(f"[INFO] Sheets    : {list(sheets.keys())}")
    print(f"[INFO] Rows      : {len(sheets['complete']):,}")

    print("[INFO] Analysing ...")
    results = analyse(sheets)

    print(f"[INFO] Writing TXT  → {txt_out}")
    write_txt(results, str(input_path), txt_out)

    print(f"[INFO] Writing XLSX → {xlsx_out}")
    write_xlsx(results, str(input_path), xlsx_out)

    print()
    print("[DONE] Summary outputs:")
    print(f"        {txt_out}")
    print(f"        {xlsx_out}")


if __name__ == "__main__":
    main()