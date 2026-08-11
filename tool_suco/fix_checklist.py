import openpyxl
from pathlib import Path

path = Path("d:/Career/I_Love_Data-main/I_Love_Data-main/tool_suco/Check list sự cố.xlsx")
wb = openpyxl.load_workbook(path)
ws = wb["Sheet1"]

# Update Row 4 (SR - REPORTDATE)
val = ws.cell(row=4, column=3).value
if val:
    ws.cell(row=4, column=3).value = val.replace('- Cột "REPORTDATE" = 1', '- Cột "REPORTDATE" = Lấy từ cột "When"')

# Update Row 9 (WO - WAPPR)
val = ws.cell(row=9, column=3).value
if val:
    ws.cell(row=9, column=3).value = val.replace('WAPRR', 'WAPPR')

# Update Row 10 (WO - REPORTDATE)
val = ws.cell(row=10, column=3).value
if val:
    ws.cell(row=10, column=3).value = val.replace('Thời gian thực hiện', 'When')

# Update Row 11 (WO - WORKLOG Đánh giá)
val = ws.cell(row=11, column=3).value
if val:
    ws.cell(row=11, column=3).value = val.replace('cột "Đánh giá"', 'cột "Đánh giá" (của Đối sách ngắn hạn)')

# Update Row 14 (LABOR - STARTDATE)
val = ws.cell(row=14, column=3).value
if val:
    ws.cell(row=14, column=3).value = val.replace('Thời gian thực hiện', 'When')

wb.save(path)
print("Checklist updated successfully.")
