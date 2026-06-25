"""
Azure Storage Performance & Metrics Report Generator
=====================================================
Reads a storage_report CSV and produces an enhanced summary .txt file.

Usage:
    python generate_storage_report.py <input.csv> [output.txt]

Columns used:
    Y  (UsedCapacityGB)            — capacity rankings
    AG (EstimatedIOPS)             — IOPS rankings  (high > 1000)
    AH (SuccessE2ELatencyMs)       — E2E latency    (high > 500 ms)
    AI (SuccessServerLatencyMs)    — Server latency (high > 500 ms)
    AJ (FileSuccessE2ELatencyMs)   — File E2E       (high > 500 ms)
    AK (FileSuccessServerLatencyMs)— File Server    (high > 500 ms)
"""

import sys
import pandas as pd
from datetime import datetime, timezone
from pathlib import Path

# ── Thresholds ──────────────────────────────────────────────────────────────
LATENCY_HIGH_MS   = 500
IOPS_HIGH         = 1000
TOP_N             = 10       # rows shown in each top/bottom table


# ── Helpers ─────────────────────────────────────────────────────────────────
def divider(char="─", width=72):
    return char * width


def section(title):
    return (
        f"\n{divider('-')}\n"
        f"  {title}\n"
        f"{divider('-')}"
    )


def fmt_row(name, value, unit="", extra=""):
    base = f"  {name:<40} {value:>12}{unit}"
    return base + (f"   {extra}" if extra else "")


def active(df, col):
    """Return rows where col is not NaN and > 0."""
    return df[df[col].notna() & (df[col] > 0)].copy()


# ── Report builder ───────────────────────────────────────────────────────────
def build_report(csv_path: str, out_path: str):
    df = pd.read_csv(csv_path)

    generated_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    total_accounts   = len(df)
    total_used_gb    = df["UsedCapacityGB"].sum()
    avg_avail        = df["AvailabilityPercent"].mean()
    avg_e2e          = active(df, "SuccessE2ELatencyMs")["SuccessE2ELatencyMs"].mean()
    total_tx         = df["Transactions"].sum()

    lines = []
    W = "=" * 72

    # ── Header ───────────────────────────────────────────────────────────────
    lines += [
        W,
        "  AZURE STORAGE PERFORMANCE & METRICS REPORT — ENHANCED SUMMARY",
        W,
        f"  Generated At     : {generated_at}",
        f"  Source CSV       : {Path(csv_path).name}",
        f"  Metrics Window   : Last 24 hours",
    ]

    # ── Overview ─────────────────────────────────────────────────────────────
    lines += [
        section("OVERVIEW"),
        f"  Total Storage Accounts : {total_accounts}",
        f"  Total Used Capacity    : {total_used_gb:,.2f} GB",
        f"  Avg Availability       : {avg_avail:.1f}%",
        f"  Avg E2E Latency        : {avg_e2e:.2f} ms",
        f"  Total Transactions     : {total_tx:,}",
    ]

    # ── SKU breakdown ─────────────────────────────────────────────────────────
    lines.append(section("SKU / REPLICATION BREAKDOWN"))
    sku_grp = df.groupby("SKU").agg(
        Accounts=("StorageAccount", "count"),
        UsedGB=("UsedCapacityGB", "sum"),
    ).sort_values("UsedGB", ascending=False)
    for sku, row in sku_grp.iterrows():
        lines.append(f"  {sku:<32} : {int(row.Accounts):>4} accounts, {row.UsedGB:>12,.2f} GB")

    # ── Capacity — TOP & BOTTOM ───────────────────────────────────────────────
    # Recalculate utilization: UsedCapacityGB (Y) / AllocatedCapacityGB (AB) * 100
    # Guard against zero/null AllocatedCapacityGB to avoid division errors
    df["CalcUtil"] = df.apply(
        lambda r: (r["UsedCapacityGB"] / r["AllocatedCapacityGB"] * 100)
        if (pd.notna(r["AllocatedCapacityGB"]) and r["AllocatedCapacityGB"] > 0)
        else None,
        axis=1,
    )

    cap = active(df, "UsedCapacityGB")

    def cap_line(r):
        util_str = f"{r.CalcUtil:.2f}%" if pd.notna(r.CalcUtil) else "N/A (no alloc)"
        return (
            f"  {r.StorageAccount:<40} "
            f"Used: {r.UsedCapacityGB:>12,.2f} GB  "
            f"Allocated: {r.AllocatedCapacityGB:>12,.2f} GB  "
            f"Util: {util_str}"
        )

    lines.append(section("TOP 20 BY MAXIMUM USED CAPACITY  [Used(Y) / Allocated(AB)]"))
    for _, r in cap.nlargest(20, "UsedCapacityGB").iterrows():
        lines.append(cap_line(r))

    lines.append(section("TOP 20 BY MINIMUM USED CAPACITY (non-zero)  [Used(Y) / Allocated(AB)]"))
    for _, r in cap.nsmallest(20, "UsedCapacityGB").iterrows():
        lines.append(cap_line(r))

    # ── E2E Latency (AH) ─────────────────────────────────────────────────────
    lines.append(section(f"HIGH E2E LATENCY ACCOUNTS — SuccessE2ELatencyMs (AH) > {LATENCY_HIGH_MS} ms"))
    e2e_act = active(df, "SuccessE2ELatencyMs")
    high_e2e = e2e_act[e2e_act["SuccessE2ELatencyMs"] > LATENCY_HIGH_MS].sort_values(
        "SuccessE2ELatencyMs", ascending=False)
    if high_e2e.empty:
        lines.append("  None — all accounts below threshold")
    else:
        for _, r in high_e2e.iterrows():
            srv = df.loc[df.StorageAccount == r.StorageAccount, "SuccessServerLatencyMs"].values[0]
            lines.append(fmt_row(r.StorageAccount, f"{r.SuccessE2ELatencyMs:.2f}", " ms",
                                 f"Server: {srv:.2f} ms"))

    lines.append(section(f"LOW E2E LATENCY ACCOUNTS — SuccessE2ELatencyMs (AH) — Bottom {TOP_N}"))
    for _, r in e2e_act.nsmallest(TOP_N, "SuccessE2ELatencyMs").iterrows():
        lines.append(fmt_row(r.StorageAccount, f"{r.SuccessE2ELatencyMs:.2f}", " ms"))

    # ── File E2E Latency (AJ) ─────────────────────────────────────────────────
    lines.append(section(f"HIGH FILE E2E LATENCY — FileSuccessE2ELatencyMs (AJ) > {LATENCY_HIGH_MS} ms"))
    fe2e_act = active(df, "FileSuccessE2ELatencyMs")
    high_fe2e = fe2e_act[fe2e_act["FileSuccessE2ELatencyMs"] > LATENCY_HIGH_MS].sort_values(
        "FileSuccessE2ELatencyMs", ascending=False)
    if high_fe2e.empty:
        lines.append("  None — no file accounts exceed threshold")
    else:
        for _, r in high_fe2e.iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.FileSuccessE2ELatencyMs:.2f}", " ms"))

    lines.append(section(f"LOW FILE E2E LATENCY — FileSuccessE2ELatencyMs (AJ) — Bottom {TOP_N}"))
    if fe2e_act.empty:
        lines.append("  No file latency data available")
    else:
        for _, r in fe2e_act.nsmallest(TOP_N, "FileSuccessE2ELatencyMs").iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.FileSuccessE2ELatencyMs:.2f}", " ms"))

    # ── Server Latency (AI) ───────────────────────────────────────────────────
    lines.append(section(f"HIGH SERVER LATENCY — SuccessServerLatencyMs (AI) > {LATENCY_HIGH_MS} ms"))
    srv_act = active(df, "SuccessServerLatencyMs")
    high_srv = srv_act[srv_act["SuccessServerLatencyMs"] > LATENCY_HIGH_MS].sort_values(
        "SuccessServerLatencyMs", ascending=False)
    if high_srv.empty:
        lines.append("  None — all accounts below threshold")
    else:
        for _, r in high_srv.iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.SuccessServerLatencyMs:.2f}", " ms"))

    lines.append(section(f"LOW SERVER LATENCY — SuccessServerLatencyMs (AI) — Bottom {TOP_N}"))
    for _, r in srv_act.nsmallest(TOP_N, "SuccessServerLatencyMs").iterrows():
        lines.append(fmt_row(r.StorageAccount, f"{r.SuccessServerLatencyMs:.2f}", " ms"))

    # ── File Server Latency (AK) ──────────────────────────────────────────────
    lines.append(section(f"HIGH FILE SERVER LATENCY — FileSuccessServerLatencyMs (AK) > {LATENCY_HIGH_MS} ms"))
    fsrv_act = active(df, "FileSuccessServerLatencyMs")
    high_fsrv = fsrv_act[fsrv_act["FileSuccessServerLatencyMs"] > LATENCY_HIGH_MS].sort_values(
        "FileSuccessServerLatencyMs", ascending=False)
    if high_fsrv.empty:
        lines.append("  None — no file server accounts exceed threshold")
    else:
        for _, r in high_fsrv.iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.FileSuccessServerLatencyMs:.2f}", " ms"))

    lines.append(section(f"LOW FILE SERVER LATENCY — FileSuccessServerLatencyMs (AK) — Bottom {TOP_N}"))
    if fsrv_act.empty:
        lines.append("  No file server latency data available")
    else:
        for _, r in fsrv_act.nsmallest(TOP_N, "FileSuccessServerLatencyMs").iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.FileSuccessServerLatencyMs:.2f}", " ms"))

    # ── IOPS (AG) ─────────────────────────────────────────────────────────────
    lines.append(section(f"HIGH IOPS ACCOUNTS — EstimatedIOPS (AG) > {IOPS_HIGH}"))
    iops_act = active(df, "EstimatedIOPS")
    high_iops = iops_act[iops_act["EstimatedIOPS"] > IOPS_HIGH].sort_values(
        "EstimatedIOPS", ascending=False)
    if high_iops.empty:
        lines.append("  None — all accounts below threshold")
    else:
        for _, r in high_iops.iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.EstimatedIOPS:,.0f}", " IOPS"))

    lines.append(section(f"LOW IOPS ACCOUNTS — EstimatedIOPS (AG) — Bottom {TOP_N} (non-zero)"))
    for _, r in iops_act.nsmallest(TOP_N, "EstimatedIOPS").iterrows():
        lines.append(fmt_row(r.StorageAccount, f"{r.EstimatedIOPS:,.0f}", " IOPS"))

    # ── Availability ──────────────────────────────────────────────────────────
    lines.append(section("LOW AVAILABILITY ACCOUNTS (< 99.9%)"))
    low_avail = df[df["AvailabilityPercent"] < 99.9][["StorageAccount", "AvailabilityPercent"]]
    if low_avail.empty:
        lines.append("  None — all accounts at 99.9%+ availability")
    else:
        for _, r in low_avail.sort_values("AvailabilityPercent").iterrows():
            lines.append(fmt_row(r.StorageAccount, f"{r.AvailabilityPercent:.3f}", "%"))

    # ── Footer ────────────────────────────────────────────────────────────────
    lines += [
        f"\n{W}",
        f"  Source CSV : {csv_path}",
        f"  Output     : {out_path}",
        W,
    ]

    report_text = "\n".join(lines)

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(report_text)

    print(f"Report written → {out_path}")
    return report_text


# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    csv_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_report_20260526_184718.csv"
    txt_file = csv_file.replace(".csv", "_enhanced_summary.txt")

    build_report(csv_file, txt_file)
