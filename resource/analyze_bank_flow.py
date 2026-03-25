# encoding=utf-8
import pandas as pd
import os
from collections import defaultdict

# 获取当前脚本所在目录
current_dir = os.path.dirname(os.path.abspath(__file__))
# 读取Excel文件
file_path = os.path.join(current_dir, "报款银行流水202410-202510xlsx.xls")

# 先尝试读取，不设置header看看结构
df_raw = pd.read_excel(file_path, header=None)
print("原始数据前10行：")
pd.set_option("display.max_columns", None)
pd.set_option("display.width", None)
print(df_raw.head(10))
print(f"\n数据形状：{df_raw.shape}")

# 检测表头位置
header_found = False
header_row = 0
for i in range(min(10, len(df_raw))):
    row_values = [str(v).strip() if pd.notna(v) else "" for v in df_raw.iloc[i]]
    if any("转入" in v or "转出" in v for v in row_values):
        header_row = i
        header_found = True
        print(f"\n检测到表头在第{i + 1}行（索引{i}）")
        break

if not header_found:
    header_row = 0
    print(f"\n未检测到明确表头，使用第{header_row + 1}行作为表头")

# 读取数据，设置表头
df = pd.read_excel(file_path, header=header_row)
print(f"\n实际读取列名：")
print(df.columns.tolist())
print(f"\n数据总行数（含表头）：{len(df)}")

# 显示前10行数据
print("\n前10行数据预览：")
print(df.head(10))

# 显示后10行数据
print("\n后10行数据预览：")
print(df.tail(10))

# 查找包含转入转出的列
debit_columns = []
credit_columns = []
for col in df.columns:
    col_str = str(col).lower()
    if (
        "转入" in col_str
        or "收入" in col_str
        or "贷方" in col_str
        or "credit" in col_str
    ):
        debit_columns.append(col)
    if (
        "转出" in col_str
        or "支出" in col_str
        or "借方" in col_str
        or "debit" in col_str
    ):
        credit_columns.append(col)

print(f"\n检测到的转入列：{debit_columns}")
print(f"检测到的转出列：{credit_columns}")

# 如果没找到，让我们看看所有列名
if not debit_columns and not credit_columns:
    print("\n未自动检测到转入转出列，将尝试数值列统计：")
    # 获取所有数值列
    numeric_cols = df.select_dtypes(include=["number"]).columns.tolist()
    print(f"数值列：{numeric_cols}")

# 开始统计
print("\n" + "=" * 50)
print("开始统计转入转出")
print("=" * 50)

total_credit = 0.0  # 转入总额
total_debit = 0.0  # 转出总额
count_credit = 0  # 转入笔数
count_debit = 0  # 转出笔数

# 如果检测到了列
if debit_columns or credit_columns:
    # 处理转入
    for col in debit_columns:
        # 计算非空值数量和总和
        col_data = df[col].dropna()
        # 只统计数值类型
        numeric_data = pd.to_numeric(col_data, errors="coerce").dropna()
        count_credit += len(numeric_data)
        total_credit += numeric_data.sum()

    # 处理转出
    for col in credit_columns:
        col_data = df[col].dropna()
        numeric_data = pd.to_numeric(col_data, errors="coerce").dropna()
        count_debit += len(numeric_data)
        total_debit += numeric_data.sum()
else:
    # 尝试分析每一行，找出转入转出
    # 遍历所有行，检查是否有转入转出数值
    print("\n尝试逐行分析：")
    for idx, row in df.iterrows():
        row_str = str(row).lower()
        # 找转入数值
        if "转入" in row_str:
            # 提取数字
            import re

            numbers = re.findall(r"\d+\.?\d*", row_str)
            for num_str in numbers:
                try:
                    num = float(num_str)
                    if num > 0:
                        total_credit += num
                        count_credit += 1
                except:
                    pass
        if "转出" in row_str:
            import re

            numbers = re.findall(r"\d+\.?\d*", row_str)
            for num_str in numbers:
                try:
                    num = float(num_str)
                    if num > 0:
                        total_debit += num
                        count_debit += 1
                except:
                    pass

# 计算净额
net_amount = total_credit - total_debit

print(f"\n统计结果：")
print(f"转入：{count_credit} 笔，总额 {total_credit:.2f} 元")
print(f"转出：{count_debit} 笔，总额 {total_debit:.2f} 元")
print(f"净增加额（转入 - 转出）：{net_amount:.2f} 元")

# 检查是否有余额列并验证
print("\n" + "=" * 50)
print("检查是否有余额列用于验证")
print("=" * 50)
balance_columns = []
for col in df.columns:
    col_str = str(col)
    if "余额" in col_str or "结余" in col_str:
        balance_columns.append(col)

if balance_columns:
    print(f"找到余额列：{balance_columns}")
    # 获取最后一行余额
    last_balance = (
        df[balance_columns[0]].dropna().iloc[-1]
        if len(df[balance_columns[0]].dropna()) > 0
        else None
    )
    if last_balance and pd.notna(last_balance):
        print(f"最后一条记录余额：{float(last_balance):.2f} 元")
    first_balance = (
        df[balance_columns[0]].dropna().iloc[0]
        if len(df[balance_columns[0]].dropna()) > 0
        else None
    )
    if first_balance and pd.notna(first_balance):
        print(f"第一条记录期初余额：{float(first_balance):.2f} 元")
        if last_balance and pd.notna(last_balance):
            expected_net = float(last_balance) - float(first_balance)
            print(f"期初余额到期末余额的变化：{expected_net:.2f} 元")
            print(f"我们计算的净变化：{net_amount:.2f} 元")
            if abs(expected_net - net_amount) < 0.1:
                print("✓ 验证通过，结果一致！")
            else:
                print("✗ 结果不一致，请检查数据！")

# 输出详细信息，按月份统计
print("\n" + "=" * 50)
print("尝试按月份统计")
print("=" * 50)

# 查找日期列
date_columns = []
for col in df.columns:
    col_str = str(col).lower()
    if (
        "日期" in col_str
        or "交易日期" in col_str
        or "time" in col_str
        or "date" in col_str
    ):
        date_columns.append(col)

if date_columns:
    print(f"找到日期列：{date_columns[0]}")
    date_col = date_columns[0]

    # 尝试找出转入转出列名
    debit_col = debit_columns[0] if debit_columns else None
    credit_col = credit_columns[0] if credit_columns else None

    if debit_col or credit_col:
        # 创建按月统计的字典
        monthly_stats = defaultdict(
            lambda: {"credit": 0, "debit": 0, "count_credit": 0, "count_debit": 0}
        )

        for idx, row in df.iterrows():
            date_val = row[date_col]
            if pd.isna(date_val):
                continue

            # 提取月份
            try:
                if isinstance(date_val, pd.Timestamp):
                    month_key = f"{date_val.year}-{date_val.month:02d}"
                else:
                    # 尝试解析
                    date_parsed = pd.to_datetime(date_val)
                    month_key = f"{date_parsed.year}-{date_parsed.month:02d}"
            except:
                continue

            # 累加转入
            if debit_col and pd.notna(row[debit_col]):
                val = pd.to_numeric(row[debit_col], errors="coerce")
                if pd.notna(val) and val > 0:
                    monthly_stats[month_key]["credit"] += val
                    monthly_stats[month_key]["count_credit"] += 1

            # 累加转出
            if credit_col and pd.notna(row[credit_col]):
                val = pd.to_numeric(row[credit_col], errors="coerce")
                if pd.notna(val) and val > 0:
                    monthly_stats[month_key]["debit"] += val
                    monthly_stats[month_key]["count_debit"] += 1

        print("\n按月统计结果：")
        print("-" * 60)
        print(
            f"{'月份':<10} {'转入笔数':<8} {'转入总额':>15} {'转出笔数':<8} {'转出总额':>15} {'净额':>15}"
        )
        print("-" * 60)
        for month in sorted(monthly_stats.keys()):
            stats = monthly_stats[month]
            net = stats["credit"] - stats["debit"]
            print(
                f"{month:<10} {stats['count_credit']:<8} {stats['credit']:>15.2f} {stats['count_debit']:<8} {stats['debit']:>15.2f} {net:>15.2f}"
            )
        print("-" * 60)

# 保存统计结果到markdown文件
result_file = os.path.join(current_dir, "报款银行流水202410-202510统计结果.md")
with open(result_file, "w", encoding="utf-8") as f:
    f.write("# 报款银行流水统计结果（2024年10月 - 2025年10月）\n\n")
    f.write("## 总体统计\n\n")
    f.write(f"- **转入总额**：{total_credit:.2f} 元，共 {count_credit} 笔\n")
    f.write(f"- **转出总额**：{total_debit:.2f} 元，共 {count_debit} 笔\n")
    f.write(f"- **净增加额**：{net_amount:.2f} 元\n\n")

    f.write("## 数据信息\n\n")
    f.write(f"- 原始文件：报款银行流水202410-202510xlsx.xls\n")
    f.write(f"- 数据总行数（不含表头）：{len(df)} 行\n")
    f.write(f"- 表头位置：第{header_row + 1}行\n\n")

    if "monthly_stats" in locals():
        f.write("## 按月统计\n\n")
        f.write("| 月份 | 转入笔数 | 转入总额 | 转出笔数 | 转出总额 | 净额 |\n")
        f.write("|------|----------|----------|----------|----------|------|\n")
        for month in sorted(monthly_stats.keys()):
            stats = monthly_stats[month]
            net = stats["credit"] - stats["debit"]
            f.write(
                f"| {month} | {stats['count_credit']} | {stats['credit']:.2f} | {stats['count_debit']} | {stats['debit']:.2f} | {net:.2f} |\n"
            )
        f.write("\n")

    f.write("\n*统计由Python脚本自动生成*\n")

print(f"\n统计结果已保存到：{result_file}")
