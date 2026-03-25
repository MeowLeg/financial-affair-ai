# encoding=utf-8
import pandas as pd
import os
import xlrd

current_dir = os.path.dirname(os.path.abspath(__file__))
file_path = os.path.join(
    current_dir, "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls"
)

wb = xlrd.open_workbook(file_path)
sh = wb.sheet_by_name("2025")
header_idx = 1
header_row = sh.row_values(header_idx)

print("'2025' sheet 表头结构:")
for i, val in enumerate(header_row[:20]):
    print(f"  索引{i}: {val}")
