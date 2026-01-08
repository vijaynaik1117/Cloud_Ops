import pandas as pd

input_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\AzureVirtualMachines.xlsx"

xls = pd.ExcelFile(input_file)
print("Available sheets:")
print(xls.sheet_names)
