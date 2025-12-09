import pandas as pd
import os

# === File Paths ===
source_file = r"C:\Reports\source.xlsx"
output_file = r"C:\Reports\sheet_diff_result.xlsx"

# === Sheet Names ===
sheet1_name = "Sheet1"
sheet2_name = "Sheet2"

print("📘 Reading Excel sheets...")
df1 = pd.read_excel(source_file, sheet_name=sheet1_name)
df2 = pd.read_excel(source_file, sheet_name=sheet2_name)

# === Normalize Column Names ===
df1.columns = df1.columns.map(lambda x: str(x).strip().lower())
df2.columns = df2.columns.map(lambda x: str(x).strip().lower())

# === Validate Required Columns ===
required_cols = [
    "subscription",
    "resourcegroup",
    "storageaccount",
    "location",
    "usedcapacity_gb",
    "usedcapacity_tb"
]
for col in required_cols:
    if col not in df1.columns or col not in df2.columns:
        raise ValueError(f"❌ Missing column '{col}' in one or both sheets.")

# === Merge Sheets on Key Columns ===
merge_keys = ["subscription", "resourcegroup", "storageaccount", "location"]
merged_df = pd.merge(
    df1, df2, on=merge_keys, how="outer", suffixes=("_sheet1", "_sheet2"), indicator=True
)

# === Calculate Differences ===
def calc_diff(val1, val2):
    try:
        return float(val2) - float(val1)
    except Exception:
        return ""

merged_df["Difference_GB"] = merged_df.apply(
    lambda row: calc_diff(row.get("usedcapacity_gb_sheet1"), row.get("usedcapacity_gb_sheet2")), axis=1
)
merged_df["Difference_TB"] = merged_df.apply(
    lambda row: calc_diff(row.get("usedcapacity_tb_sheet1"), row.get("usedcapacity_tb_sheet2")), axis=1
)

# === Create Final Output ===
final_cols = [
    "subscription",
    "resourcegroup",
    "storageaccount",
    "location",
    "usedcapacity_gb_sheet1",
    "usedcapacity_gb_sheet2",
    "Difference_GB",
    "usedcapacity_tb_sheet1",
    "usedcapacity_tb_sheet2",
    "Difference_TB"
]
final_df = merged_df[final_cols].copy()

# === Rename Columns for Clean Output ===
final_df.rename(
    columns={
        "usedcapacity_gb_sheet1": "UsedCapacity_GB_Sheet1",
        "usedcapacity_gb_sheet2": "UsedCapacity_GB_Sheet2",
        "usedcapacity_tb_sheet1": "UsedCapacity_TB_Sheet1",
        "usedcapacity_tb_sheet2": "UsedCapacity_TB_Sheet2"
    },
    inplace=True
)

# === Save Results ===
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    final_df.to_excel(writer, sheet_name="Difference_Report", index=False)

print(f"✅ Difference report created: {output_file}")
print(f"🧾 Total rows in report: {len(final_df)}")
