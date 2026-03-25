# encoding=utf-8
import pandas as pd
import os

current_dir = os.path.dirname(os.path.abspath(__file__))

files = [
    "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls",
    "2025年度（岱山）.xlsx",
    "2025年度两报征订发票和收款收据登记清单（嵊泗站）.xls",
    "2025年度两报征订发票和收款收据登记清单9.29（定海）.xls",
    "2025年度两报征订发票和收款收据登记清单10.31--何（普陀）.xls",
]

for f in files:
    print(f"\n===== {f} =====")
    xl = pd.ExcelFile(os.path.join(current_dir, f))
    print(f"Sheet名称列表: {xl.sheet_names}")
    print(f"Sheet数量: {len(xl.sheet_names)}")
