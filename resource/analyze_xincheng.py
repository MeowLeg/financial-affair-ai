# encoding=utf-8
import pandas as pd
import os
import xlrd
from datetime import datetime

# 获取当前脚本所在目录
current_dir = os.path.dirname(os.path.abspath(__file__))
# 读取Excel文件中所有sheet
file_path = os.path.join(
    current_dir, "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls"
)

# 使用xlrd读取，正确过滤隐藏行
wb = xlrd.open_workbook(file_path, on_demand=True)

# 只读取第一个sheet（数据在第一个sheet）
sheet_names = wb.sheet_names()
print(f"文件包含sheet：{sheet_names}")

sh = wb.sheet_by_index(0)
print(f"\n读取第一个sheet：{sheet_names[0]}")

# 获取所有可见行（排除隐藏行）
visible_rows = []
header_row = None
header_idx = 0  # 表头都在第一行（索引0）

for row_idx in range(sh.nrows):
    # xlrd中检查行是否隐藏
    hidden = False
    try:
        if row_idx < len(sh.rowinfo) and sh.rowinfo[row_idx].hidden:
            hidden = True
    except:
        pass
    if hidden:
        continue  # 跳过隐藏行

    if row_idx == header_idx:  # 表头行
        header_row = sh.row_values(row_idx)
        continue

    # 可见行，添加
    row_values = sh.row_values(row_idx)
    # 确保所有行都和表头一样长
    if len(row_values) < len(header_row):
        row_values += [None] * (len(header_row) - len(row_values))
    elif len(row_values) > len(header_row):
        row_values = row_values[: len(header_row)]
    visible_rows.append(row_values)

# 释放资源
wb.unload_sheet(sheet_names[0])
wb.release_resources()

print(f"成功读取，共 {len(visible_rows)} 可见行（已排除隐藏行）")

# 创建DataFrame，使用原始表头
df = pd.DataFrame(visible_rows, columns=header_row)

# 输出基本信息
total_records = len(df)
print(f"\n所有sheet合并后总记录数：{total_records}")

# 输出前50行所有列数据（用户要求）
print("\n" + "=" * 80)
print("前50行所有列完整数据：")
print("=" * 80)
pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", 50)
pd.set_option("display.width", None)
pd.set_option("display.max_colwidth", 50)
print(df.head(50).to_string())
print("=" * 80 + "\n")

# 重新设置列名 - 根据实际数据结构调整
df.columns = list(range(len(df.columns)))

# 根据用户反馈修正，最终正确列映射：
# 用户说1489行：应该为15份，单价288，总额4320
# 之前错误显示：份数288，单价4320 → 说明我们把单价放到了份数位置，所以整体偏右一位
# 正确列索引（根据前50行原始数据修正）：
# Excel列 A=0, B=1, C=2, D=3, E=4, F=5, G=6, H=7, I=8, J=9, K=10, L=11, M=12, R=17
# 表头第0行：
# A0:日期, B0:发票号码, C0:单位名称（个人）, D0:收据号, E0:征订人姓名, F0:征订人属性,
# G0:商品名称, H0:商品属性, I0:份数, J0:单价, K0:总额, L0:冲红状态, M0:付款方式, ..., R列是退回标注
# 用户确认：
# - 付款方式在M列（索引12） ✓
# - 退回标注在R列（索引17） ✓
# 修正：之前单位名称和收据号位置颠倒了！
column_mapping = {
    0: "开票日期",  # A列（索引0）：开票日期
    1: "发票号码",  # B列（索引1）：发票号码
    2: "单位名称（个人）",  # C列（索引2）：单位名称（个人）- 修正：这里才是单位名称！之前错放给了收据号
    3: "收据号",  # D列（索引3）：收据号 - 修正
    4: "征订人姓名",  # E列（索引4）：征订人姓名
    5: "征订人属性",  # F列（索引5）：征订人属性
    6: "商品名称",  # G列（索引6）：商品名称
    7: "商品属性",  # H列（索引7）：商品属性（老年证，个人，单位等）
    8: "份数",  # I列（索引8）：份数数值
    9: "单价",  # J列（索引9）：单价数值
    10: "总额",  # K列（索引10）：总额数值
    11: "冲红状态",  # L列（索引11）：冲红状态
    12: "付款方式",  # M列（索引12）：用户确认付款方式在M列 ✓
    17: "退回标注",  # R列（索引17）：用户提示退回标注在R列 ✓
}

# 应用列名映射，未映射的保持原索引
for idx, name in column_mapping.items():
    if idx < len(df.columns):
        df.rename(columns={idx: name}, inplace=True)

print("\n列名：")
print(df.columns.tolist())
print("\n数据形状：", df.shape)
print("\n前10行数据：")
pd.set_option("display.max_columns", None)
pd.set_option("display.width", None)
display_cols = [
    col
    for col in [
        "开票日期",
        "红蓝票",
        "单位名称（个人）",
        "征订人姓名",
        "征订人属性",
        "商品名称",
        "份数",
        "单价",
        "总额",
        "付款方式",
    ]
    if col in df.columns
]
print(df[display_cols].head(10))

# 查看付款方式有哪些种类
if "付款方式" in df.columns:
    print("\n所有付款方式：")
    print(df["付款方式"].value_counts(dropna=False))

# 计算总记录中的有效交易
# 排除所有空行（开票日期和总额都为空的）
df_non_empty = df.copy()
if "开票日期" in df.columns and "总额" in df.columns:
    df_non_empty = df.dropna(subset=["开票日期", "总额"], how="all")

# 检查Excel底部是否有总计
# 读取最后20行看看
print("\n最后20行数据（仅显示关键列）：")
last_rows = df_non_empty
if (
    "开票日期" in df_non_empty.columns
    and "总额" in df_non_empty.columns
    and "付款方式" in df_non_empty.columns
):
    last_rows = (
        df_non_empty[["开票日期", "总额", "付款方式"]].dropna(how="all").tail(10)
    )
print(last_rows)

# 检查是否有汇总行
has_total = False
last_total = None
max_amount = 0
last_total_row = None
if "总额" in df.columns:
    # 将总额转换为数值
    df["总额"] = pd.to_numeric(df["总额"], errors="coerce")
    # 检查总额列是否有大数值
    max_amount = df["总额"].max()
    print(f"最大总额值：{max_amount:.2f} 元")
    # 判断是否是汇总行
    if max_amount > 1000000:
        last_total_row = df[df["总额"] == max_amount]
        last_total = max_amount
        print(f"找到汇总行，总额：{last_total:.2f} 元")

# 分离出有效交易记录（排除汇总行，排除空行）
if last_total is not None:
    mask = df["总额"] == max_amount
    df_valid = df[~mask]
else:
    df_valid = df.copy()

# 排除所有完全空行，同时排除开票日期为空且总额也为空的行
if "开票日期" in df_valid.columns and "总额" in df_valid.columns:
    df_valid = df_valid.dropna(subset=["开票日期", "总额"], how="all")

# 去除所有付款方式为空但总额又等于last_total的情况
if last_total is not None:
    df_valid = df_valid[
        ~((df_valid["付款方式"].isna()) & (df_valid["总额"] == last_total))
    ]

# 重新排除完全空行
df_valid = df_valid.dropna(how="all")
valid_count = len(df_valid)

# 计算所有有效交易净额（仅保留2025年付款记录）
# 转换单价和份数为数值，计算总额
if "份数" in df_valid.columns:
    df_valid["份数"] = pd.to_numeric(df_valid["份数"], errors="coerce")
if "单价" in df_valid.columns:
    df_valid["单价"] = pd.to_numeric(df_valid["单价"], errors="coerce")


# 如果总额为空，使用份数 * 单价计算
# 修正：份数在J列已经是数值，单价在K列已经是数值，但是之前错位把单价放到了份数位置
# 现在修正位置后，总额在L列（索引11），确保正确提取
def calculate_total(row):
    if "总额" in row and pd.notna(pd.to_numeric(row["总额"], errors="coerce")):
        total_val = pd.to_numeric(row["总额"], errors="coerce")
        # 如果总额是字符串公式，跳过返回0
        if isinstance(total_val, str) and "=" in total_val:
            return 0
        return total_val
    elif (
        "份数" in row
        and "单价" in row
        and pd.notna(pd.to_numeric(row["份数"], errors="coerce"))
        and pd.notna(pd.to_numeric(row["单价"], errors="coerce"))
    ):
        f = pd.to_numeric(row["份数"], errors="coerce")
        p = pd.to_numeric(row["单价"], errors="coerce")
        return f * p
    else:
        return 0


df_valid["总额_calc"] = df_valid.apply(calculate_total, axis=1)
df_valid["总额_calc"] = pd.to_numeric(df_valid["总额_calc"], errors="coerce")


# 用户说明：该文件中2024年开票的也应该算到25年的统计里
# 所以不再过滤年份，保留所有有效交易记录
df_2025 = df_valid.copy()
total_net = float(df_2025["总额_calc"].sum())

# 各付款方式分类统计
payment_stats = []
if "付款方式" in df_2025.columns:
    # 获取所有非空付款方式的值，转换为字符串排序
    payment_methods = df_2025["付款方式"].dropna().unique()
    # 将所有方法转换为字符串，避免datetime和str比较错误
    for method in sorted(payment_methods, key=lambda x: str(x)):
        if pd.isna(method):
            continue
        filtered = df_2025[df_2025["付款方式"] == method]
        total = filtered["总额_calc"].sum()
        count = len(filtered)
        payment_stats.append((str(method), count, total))

    # 处理未知/空付款方式
    unknown_df = df_2025[df_2025["付款方式"].isna()].dropna(
        subset=["份数", "单价"], how="all"
    )
    if len(unknown_df) > 0:
        # 排除汇总行
        if last_total is not None:
            unknown_df = unknown_df[unknown_df["总额_calc"] < last_total]
        unknown_total = unknown_df["总额_calc"].sum()
        unknown_count = len(unknown_df)
        payment_stats.append(("(空/未知)", unknown_count, unknown_total))

# 分析未知/空付款方式中的冲红记录，用户要求列出所有未知付款方式具体行
unknown_analysis = ""
if "付款方式" in df_valid.columns:
    unknown_df = df_valid[df_valid["付款方式"].isna()].dropna(
        subset=["总额"], how="all"
    )
    if last_total is not None:
        unknown_df = unknown_df[unknown_df["总额"] < 1000000]  # 排除汇总行
    # 确保总额列已经是数值类型
    unknown_df["总额"] = pd.to_numeric(unknown_df["总额"], errors="coerce")
    # 过滤有效记录（有金额的）
    unknown_df = unknown_df[pd.notna(unknown_df["总额"]) & (unknown_df["总额"] > 0)]
    if len(unknown_df) > 0:
        unknown_analysis = f"未知/空付款方式共 {len(unknown_df)} 条有效记录：\n\n"
        unknown_analysis += "| 行号 | 开票日期 | 单位名称 | 征订人 | 商品名称 | 份数 | 单价 | 总额(元) |\n"
        unknown_analysis += "|------|---------|----------|--------|----------|------|------|---------|\n"
        for idx, row in unknown_df.iterrows():
            line_num = (
                idx + 2
            )  # Excel表头在第1行(index=0)，数据从第2行开始，所以 idx+2 = Excel实际行号
            date = row["开票日期"] if pd.notna(row["开票日期"]) else ""
            unit = row["单位名称（个人）"] if pd.notna(row["单位名称（个人）"]) else ""
            name = row["征订人姓名"] if pd.notna(row["征订人姓名"]) else ""
            prod = row["商品名称"] if pd.notna(row["商品名称"]) else ""
            cnt = row["份数"] if pd.notna(row["份数"]) else ""
            price = row["单价"] if pd.notna(row["单价"]) else ""
            amt = float(row["总额"]) if pd.notna(row["总额"]) else 0
            unknown_analysis += f"| {line_num} | {date} | {unit} | {name} | {prod} | {cnt} | {price} | {amt:.2f} |\n"
    else:
        unknown_analysis = "没有找到未知/空付款方式有效记录。\n"

# 列出退订付款方式具体行
refund_analysis = ""
if "付款方式" in df_2025.columns:
    refund_df = df_2025[df_2025["付款方式"].astype(str).str.contains("退订", na=False)]
    if len(refund_df) > 0:
        refund_analysis = f"\n\n## 五、退订记录详细信息\n\n退订付款方式共 {len(refund_df)} 条记录：\n\n"
        refund_analysis += "| 行号 | 开票日期 | 单位名称 | 征订人 | 商品名称 | 份数 | 单价 | 总额(元) |\n"
        refund_analysis += "|------|---------|----------|--------|----------|------|------|---------|\n"
        for idx, row in refund_df.iterrows():
            line_num = (
                idx + 2
            )  # Excel表头在第1行(index=0)，数据从第2行开始，所以 idx+2 = Excel实际行号
            date = row["开票日期"] if pd.notna(row["开票日期"]) else ""
            unit = row["单位名称（个人）"] if pd.notna(row["单位名称（个人）"]) else ""
            name = row["征订人姓名"] if pd.notna(row["征订人姓名"]) else ""
            prod = row["商品名称"] if pd.notna(row["商品名称"]) else ""
            cnt = row["份数"] if pd.notna(row["份数"]) else ""
            price = row["单价"] if pd.notna(row["单价"]) else ""
            amt = float(row["总额_calc"])
            refund_analysis += f"| {line_num} | {date} | {unit} | {name} | {prod} | {cnt} | {price} | {amt:.2f} |\n"

# 生成Markdown报告
now = datetime.now()
analysis_date = now.strftime("%Y年%m月%d日")

report = f"# 2025年度（新城）分析结果\n\n"
report += f"## 一、文件基本信息\n"
report += f"- 文件名称：（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xlsx\n"
report += f"- 总记录数：{total_records} 条（含空行和末尾汇总行）\n"
report += f"- 有效交易记录数：{valid_count} 条\n"
report += f"- 所有有效交易净额（扣除冲红后）：**{total_net:,.2f} 元**\n\n"

report += f"## 二、各付款方式分类统计\n\n"
report += f"| 付款方式 | 笔数 | 净额(元) |\n"
report += f"|---------|-----|---------|\n"
for method, count, total in sorted(payment_stats, key=lambda x: -x[2]):
    report += f"| {method} | {count} | {total:,.2f} |\n"
# 增加合计
total_count = sum(count for _, count, _ in payment_stats)
total_payment = sum(total for _, _, total in payment_stats)
report += f"| **合计** | **{total_count}** | **{total_payment:,.2f}** |\n\n"

# 添加未知付款方式分析
if len(unknown_analysis) > 0:
    report += f"## 三、未知/空付款方式分析\n\n"
    report += f"{unknown_analysis}\n"
else:
    report += f"## 三、未知/空付款方式分析\n\n"
    report += f"没有找到未知/空付款方式有效记录。\n\n"

report += f"## 四、验证结论\n\n"
report += f"1. **整体验证**：所有有效交易记录（排除末尾汇总行，扣除冲红）净额为 **{total_net:,.2f} 元**\n"
if last_total is not None:
    report += f"2. **文件末尾总计**：{last_total:,.2f} 元\n"
    if abs(total_net - last_total) < 0.1:
        report += "3. **计算匹配**：计算结果与文件末尾总计数值基本一致，整体计算正确\n"
    else:
        report += f"3. **计算差异**：计算结果与文件末尾总计相差 {abs(total_net - last_total):,.2f} 元，请手工复核\n"
else:
    report += "2. **未找到文件末尾总计行，无法进行整体匹配验证**\n"

# 添加退订分析
if len(refund_analysis) > 0:
    report += refund_analysis + "\n"

# 添加分析时间
report += f"\n---\n\n*分析时间：{analysis_date}*\n*分析工具：Python pandas*\n"

# 保存报告到文件
output_path = os.path.join(current_dir, "新城2025年度分析结果.md")
with open(output_path, "w", encoding="utf-8") as f:
    f.write(report)

print(f"\n\n分析完成！报告已保存到：{output_path}")
print("\n" + "=" * 50)
print(f"总净额：{total_net:,.2f} 元")
print("=" * 50)
