import openpyxl
from pathlib import Path
import sys

sys.stdout.reconfigure(encoding="utf-8")

path = Path("d:/Career/I_Love_Data-main/I_Love_Data-main/tool_suco/Template sum sự cố_NBF_đội MC_v1  input.xlsx")
wb = openpyxl.load_workbook(path, data_only=True)
ws = wb["Sheet1"]

print("--- Data Row ---")
# Print headers (row 1 and 2 merged logic roughly)
headers1 = [str(c).strip() if c is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
headers2 = [str(c).strip() if c is not None else "" for c in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
merged_headers = []
for h1, h2 in zip(headers1, headers2):
    if h2: merged_headers.append(f"{h1}_{h2}" if h1 else h2)
    else: merged_headers.append(h1)

print("Headers:", merged_headers)

for i, row in enumerate(ws.iter_rows(min_row=3, max_row=5, values_only=True)):
    if not any(row): continue
    data = [str(c).strip() if c is not None else "" for c in row]
    print(f"\nRow {i+3}:")
    for h, d in zip(merged_headers, data):
        if d: print(f"  {h}: {d}")
