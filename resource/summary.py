# encoding=utf-8
import pandas as pd
import os
import xlrd
from datetime import datetime
from collections import defaultdict

# 定义5个文件信息
files = [
    {
        "name": "新城",
        "path": "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls",
        "type": "xlrd",  # 使用xlrd读取，过滤隐藏行
        "header_idx": 1,
        "sheets": ["2025", "小记者"],  # 需要统计的sheet，其他sheet是未达账等，不统计
    },
    {
        "name": "岱山",
        "path": "2025年度（岱山）.xlsx",
        "type": "pandas",  # 使用pandas直接读取
        "header_idx": 1,
        "sheets": ["Sheet1", "小记者"],
    },
    {
        "name": "嵊泗",
        "path": "2025年度两报征订发票和收款收据登记清单（嵊泗站）.xls",
        "type": "xlrd",
        "header_idx": 1,
        "sheets": ["Sheet1", "小记者"],
    },
    {
        "name": "定海",
        "path": "2025年度两报征订发票和收款收据登记清单9.29（定海）.xls",
        "type": "xlrd",
        "header_idx": 1,
        "sheets": ["Sheet1", "Sheet2", "Sheet3"],  # 三个sheet都需要统计
    },
    {
        "name": "普陀",
        "path": "2025年度两报征订发票和收款收据登记清单10.31--何（普陀）.xls",
        "type": "xlrd",
        "header_idx": 1,
        "sheets": ["Sheet1", "Sheet2", "Sheet3"],  # 三个sheet都需要统计
    },
]

# 需要的关键字段名称（匹配表头中的关键词）
target_columns = {
    "name_keywords": ["征订人姓名", "征订人"],  # 匹配征订人姓名列的关键词
    "amount_keywords": ["总额", "总金额", "金额"],  # 匹配总额列的关键词
    "copies_keywords": ["份数"],  # 匹配份数列的关键词
    "price_keywords": ["单价"],  # 匹配单价列的关键词
}

# 获取当前脚本所在目录
current_dir = os.path.dirname(os.path.abspath(__file__))

# 用于存储所有征订人统计数据
# 结构: {name: {"count": int, "total_amount": float, "copies": float, "regions": set}}
subscriber_stats = defaultdict(
    lambda: {"count": 0, "total_amount": 0.0, "copies": 0.0, "regions": set()}
)

# 统计所有文件
total_all_records = 0
total_valid_records = 0
grand_total_amount = 0.0
grand_total_copies = 0.0


def find_column_by_keywords(df, keywords):
    """根据关键词在列名中查找匹配的列"""
    for col in df.columns:
        col_str = str(col).strip()
        for kw in keywords:
            if kw in col_str or col_str == kw:
                return col
    return None


for file_info in files:
    print(f"\n{'=' * 60}")
    print(f"正在处理文件: {file_info['name']} - {file_info['path']}")
    print(f"{'=' * 60}")

    file_path = os.path.join(current_dir, file_info["path"])
    sheets_to_process = file_info["sheets"]
    print(f"需要处理的sheet: {sheets_to_process}")

    header_idx = file_info["header_idx"]
    total_visible_rows_before = 0

    if file_info["type"] == "xlrd":
        # 使用xlrd读取，过滤隐藏行
        wb = xlrd.open_workbook(file_path, on_demand=True)
        all_dfs = []

        for sheet_name in sheets_to_process:
            print(f"  读取sheet: {sheet_name}")
            try:
                sh = wb.sheet_by_name(sheet_name)
            except Exception as e:
                print(f"  错误: 找不到sheet {sheet_name}，跳过: {e}")
                continue

            # 获取表头
            if sh.nrows <= header_idx:
                print(f"  警告: sheet {sheet_name} 行数少于表头索引 {header_idx}，跳过")
                continue

            # 获取表头并清理
            current_header = [str(cell).strip() for cell in sh.row_values(header_idx)]
            current_header = [
                h if h else f"col_{i}" for i, h in enumerate(current_header)
            ]

            visible_rows_in_sheet = []
            for row_idx in range(sh.nrows):
                # 检查行是否隐藏
                hidden = False
                try:
                    if row_idx < len(sh.rowinfo) and sh.rowinfo[row_idx].hidden:
                        hidden = True
                except Exception:
                    pass
                if hidden:
                    continue

                if row_idx == header_idx:
                    continue  # 表头已经单独获取

                row_values = sh.row_values(row_idx)
                # 补齐/截断到表头长度
                if len(row_values) < len(current_header):
                    row_values += [None] * (len(current_header) - len(row_values))
                elif len(row_values) > len(current_header):
                    row_values = row_values[: len(current_header)]
                visible_rows_in_sheet.append(row_values)

            # 创建当前sheet的DataFrame
            df_sheet = pd.DataFrame(visible_rows_in_sheet, columns=current_header)
            all_dfs.append(df_sheet)
            total_visible_rows_before += len(visible_rows_in_sheet)
            print(f"    添加 {len(visible_rows_in_sheet)} 可见行")

        wb.release_resources()

        if not all_dfs:
            print(f"错误: 在任何sheet中没有读取到数据，跳过此文件")
            continue

        df = pd.concat(all_dfs, ignore_index=True)
        total_records_file = len(df)
        print(f"文件读取完成，共 {total_visible_rows_before} 可见行（已排除隐藏行）")

    else:  # pandas直接读取
        all_dfs = []
        for sheet_name in sheets_to_process:
            print(f"  读取sheet: {sheet_name}")
            try:
                df_sheet = pd.read_excel(
                    file_path, sheet_name=sheet_name, header=header_idx
                )
                # 使用表头行作为列名并清理
                df_sheet.columns = [str(col).strip() for col in df_sheet.columns]
                df_sheet.columns = [
                    h if h else f"col_{i}" for i, h in enumerate(df_sheet.columns)
                ]
                all_dfs.append(df_sheet)
                print(f"    添加 {len(df_sheet)} 行")
            except Exception as e:
                print(f"  错误: 读取sheet {sheet_name} 失败，跳过: {e}")
                continue

        if not all_dfs:
            print(f"错误: 没有成功读取任何sheet，跳过此文件")
            continue

        df = pd.concat(all_dfs, ignore_index=True)
        total_records_file = len(df)
        print(f"文件读取完成，共 {total_records_file} 行")

    # 根据表头名称动态查找关键字段
    name_col = find_column_by_keywords(df, target_columns["name_keywords"])
    amount_col = find_column_by_keywords(df, target_columns["amount_keywords"])
    copies_col = find_column_by_keywords(df, target_columns["copies_keywords"])
    price_col = find_column_by_keywords(df, target_columns["price_keywords"])

    print(
        f"  找到列: 征订人姓名={name_col}, 总额={amount_col}, 份数={copies_col}, 单价={price_col}"
    )

    # 检查关键字段是否存在
    if name_col is None or amount_col is None or copies_col is None:
        print(f"警告: 文件缺少必要字段，跳过此文件")
        print(f"  缺少: 征订人姓名✓" if name_col else "  缺少: 征订人姓名✗")
        print(f"  缺少: 总额✓" if amount_col else "  缺少: 总额✗")
        print(f"  缺少: 份数✓" if copies_col else "  缺少: 份数✗")
        continue

    # 转换数值类型
    df[amount_col] = pd.to_numeric(df[amount_col], errors="coerce")
    df[copies_col] = pd.to_numeric(df[copies_col], errors="coerce")
    if price_col is not None:
        df[price_col] = pd.to_numeric(df[price_col], errors="coerce")

    # 检查是否有汇总行（大数值）
    max_amount = df[amount_col].max()
    if max_amount > 1000000:
        print(f"找到汇总行，总额: {max_amount:.2f}，排除该记录")
        df = df[df[amount_col] != max_amount]

    # 排除所有空行（征订人姓名为空且总额为空）
    df_valid = df.dropna(subset=[name_col, amount_col], how="all")
    df_valid = df_valid.dropna(how="all")

    # 确保征订人姓名是字符串
    df_valid[name_col] = df_valid[name_col].astype(str).str.strip()
    # 移除空字符串或nan的征订人
    df_valid = df_valid[
        (~df_valid[name_col].isna())
        & (df_valid[name_col] != "")
        & (df_valid[name_col] != "nan")
    ]

    valid_count = len(df_valid)
    total_all_records += total_records_file
    total_valid_records += valid_count
    print(f"有效记录数: {valid_count} 条")

    # 统计此文件中每个征订人的数据
    for idx, row in df_valid.iterrows():
        name = row[name_col]
        if not name or name == "nan":
            continue

        # 获取金额，如果总额为空尝试份数 * 单价
        amount = 0.0
        if pd.notna(row[amount_col]):
            amount = float(row[amount_col])

        if (
            amount == 0
            and price_col is not None
            and pd.notna(row[copies_col])
            and pd.notna(row[price_col])
        ):
            amount = float(row[copies_col]) * float(row[price_col])

        # 获取份数
        copies = 0.0
        if pd.notna(row[copies_col]):
            copies = float(row[copies_col])

        # 更新统计
        subscriber_stats[name]["count"] += 1
        subscriber_stats[name]["total_amount"] += amount
        subscriber_stats[name]["copies"] += copies
        subscriber_stats[name]["regions"].add(file_info["name"])

        # 更新总计
        grand_total_amount += amount
        grand_total_copies += copies

    print(f"当前文件处理完成，累计征订人: {len(subscriber_stats)} 位")

# 生成统计报告
now = datetime.now()
analysis_date = now.strftime("%Y年%m月%d日")

report = f"# 2025年度两报征订按征订人姓名统计结果\n\n"
report += f"## 一、汇总信息\n\n"
report += f"- 统计文件数量: {len(files)} 个（新城、岱山、嵊泗、定海、普陀）\n"
report += f"- 所有文件总记录数: {total_all_records} 条\n"
report += f"- 有效统计记录数: {total_valid_records} 条\n"
report += f"- 涉及征订人总数: {len(subscriber_stats)} 位\n"
report += f"- 所有征订订单总金额: **{grand_total_amount:,.2f} 元**\n"
report += f"- 所有征订订单总份数: **{grand_total_copies:.0f} 份**\n\n"

report += f"## 二、按征订人姓名统计（按金额降序排列）\n\n"
report += f"| 序号 | 征订人姓名 | 订单数 | 总份数 | 总金额(元) | 所属地区 |\n"
report += f"|------|----------|--------|--------|-----------|----------|\n"

# 按总金额降序排序
sorted_subscribers = sorted(
    subscriber_stats.items(), key=lambda x: -x[1]["total_amount"]
)

for i, (name, stats) in enumerate(sorted_subscribers, 1):
    regions = "、".join(sorted(stats["regions"]))
    report += f"| {i} | {name} | {stats['count']} | {stats['copies']:.0f} | {stats['total_amount']:,.2f} | {regions} |\n"

# 添加汇总行
report += f"| | **合计** | **{sum(s['count'] for _, s in subscriber_stats.items())}** | **{grand_total_copies:.0f}** | **{grand_total_amount:,.2f}** | - |\n"

report += f"\n---\n\n*统计时间: {analysis_date}*\n*统计工具: Python pandas*\n"

# 保存报告
output_path = os.path.join(current_dir, "全区域按征订人姓名统计结果.md")
with open(output_path, "w", encoding="utf-8") as f:
    f.write(report)

print(f"\n{'=' * 60}")
print(f"统计完成！")
print(f"- 涉及征订人: {len(subscriber_stats)} 位")
print(f"- 总金额: {grand_total_amount:,.2f} 元")
print(f"- 总份数: {grand_total_copies:.0f} 份")
print(f"- 报告已保存到: {output_path}")
print(f"{'=' * 60}")
