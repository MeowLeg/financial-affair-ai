import xlrd
import os

current_dir = os.path.dirname(os.path.abspath(__file__))

files = [
    ("定海", "2025年度两报征订发票和收款收据登记清单9.29（定海）.xls"),
    ("嵊泗", "2025年度两报征订发票和收款收据登记清单（嵊泗站）.xls"),
    ("普陀", "2025年度两报征订发票和收款收据登记清单10.31--何（普陀）.xls"),
    ("新城", "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls"),
]

for name, path in files:
    print(f"\n===== {name} 文件 =====")
    full_path = os.path.join(current_dir, path)
    wb = xlrd.open_workbook(full_path)
    ws = wb.sheet_by_index(0)
    for i in range(min(10, ws.nrows)):
        row = ws.row_values(i)
        cells = []
        for j, val in enumerate(row):
            s = str(val).strip()
            if s:
                cells.append(f"[{j}] {s[:40]}")
        print(f"行 {i}: {' | '.join(cells)}")
    print(f"总列数: {ws.ncols}")
