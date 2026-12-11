from openpyxl import load_workbook

wb = load_workbook("Source data for Customer_Template___v1.xlsx")
ws = wb["General Data"]
tab_color = ws.sheet_properties.tabColor
print(tab_color.rgb if tab_color else "No Color")
