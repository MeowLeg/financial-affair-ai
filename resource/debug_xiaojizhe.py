# encoding=utf-8
import pandas as pd
import os
import xlrd

current_dir = os.path.dirname(os.path.abspath(__file__))
file_path = os.path.join(
    current_dir, "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls"
)

wb = xlrd.open_workbook(file_path)
sh = wb.sheet_by_name("小记者")
print("小记者 sheet 总行数:", sh.nrows)
print("表头行索引是1，所以数据从第2行开始")

header_idx = 1
header_row = sh.row_values(header_idx)
print("表头前10列:", header_row[:10])

# 输出前20行数据看看
print("\n前20行数据:")
for row_idx in range(header_idx + 1, min(header_idx + 20, sh.nrows)):
    row = sh.row_values(row_idx)
    name = row[4] if len(row) > 4 else "空"
    amount = row[10] if len(row) > 10 else "空"
    print(f"行{row_idx}: 征订人姓名 = {name}, 总额 = {amount}")

# 输出完整表头所有列
print("\n完整表头所有列(显示列索引):")
for i, val in enumerate(header_row):
    print(f"  索引{i}: {val}")

# 查找杨玉莹，检查所有列
print('\n查找包含"杨玉"或"莹"的记录，检查所有列:')
found = []
for row_idx in range(sh.nrows):
    row = sh.row_values(row_idx)
    for col_idx, cell_val in enumerate(row):
        cell_str = str(cell_val)
        if "杨" in cell_str or "玉" in cell_str or "莹" in cell_str:
            found.append((row_idx, col_idx, cell_str, row))

for row_idx, col_idx, cell_str, row in found:
    print(f"行{row_idx}, 列{col_idx}: {cell_str}")
    print(f"  整行前15列: {row[:15]}")
