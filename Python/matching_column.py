import pandas as pd


input_file  = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\AzureVirtualMachines.xlsx"
output_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_agents_updated.xlsx"

SOURCE_SHEET = "Sheet1"
TARGET_SHEET = "Sheet2"   # <-- change based on your Excel

# Read sheets
sheet1 = pd.read_excel(input_file, sheet_name=SOURCE_SHEET)
sheet2 = pd.read_excel(input_file, sheet_name=TARGET_SHEET)

# Normalize VM NAME for matching
sheet1["VM NAME"] = sheet1["VM NAME"].astype(str).str.strip().str.lower()
sheet2["VM NAME"] = sheet2["VM NAME"].astype(str).str.strip().str.lower()

# Columns to copy
agent_cols = ["VM NAME", "AMA agent", "OMS/MMA agent", "Agent"]
sheet1_agents = sheet1[agent_cols]

# Merge
merged = sheet2.merge(
    sheet1_agents,
    on="VM NAME",
    how="left",
    suffixes=("", "_src")
)

# Update only target columns
for col in ["AMA agent", "OMS/MMA agent", "Agent"]:
    merged[col] = merged[f"{col}_src"].combine_first(merged[col])
    merged.drop(columns=[f"{col}_src"], inplace=True)

# Write output
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    sheet1.to_excel(writer, sheet_name=SOURCE_SHEET, index=False)
    merged.to_excel(writer, sheet_name=TARGET_SHEET, index=False)

print(f"✅ Sheet '{TARGET_SHEET}' updated successfully")
print(f"📄 Output file: {output_file}")
