# encoding=utf-8
import pandas as pd
import os
from collections import defaultdict

# 获取当前脚本所在目录
current_dir = os.path.dirname(os.path.abspath(__file__))
# 读取Excel文件
file_path = os.path.join(current_dir, "2025年度（岱山）.xlsx")
df = pd.read_excel(file_path, header=1)  # 第二行（索引1）作为表头

# 重新设置列名
df.columns = [
    "开票日期",
    "红蓝票",
    "发票号码",
    "单位名称（个人）",
    "收据号",
    "征订人姓名",
    "征订人属性",
    "商品名称",
    "商品属性",
    "份数",
    "单价",
    "总额",
    "冲红状态",
    "付款方式",
    "付款时间",
    "计划内",
    "计划外",
    "日报份数",
    "Unnamed: 18",
    "Unnamed: 19",
    "Unnamed: 20",
    "Unnamed: 21",
    "Unnamed: 22",
    "Unnamed: 23",
    "日报报款",
    "Unnamed: 25",
    "Unnamed: 26",
    "Unnamed: 27",
    "晚报份数",
    "Unnamed: 29",
    "Unnamed: 30",
    "Unnamed: 31",
    "Unnamed: 32",
    "Unnamed: 33",
    "Unnamed: 34",
    "晚报报款",
    "Unnamed: 36",
    "Unnamed: 37",
    "Unnamed: 38",
    "Unnamed: 39",
    "Unnamed: 40",
    "Unnamed: 41",
    "Unnamed: 42",
    "Unnamed: 43",
]

print("列名：")
print(df.columns.tolist())
print("\n数据形状：", df.shape)
print("\n前10行数据：")
pd.set_option("display.max_columns", None)
pd.set_option("display.width", None)
print(
    df[
        [
            "开票日期",
            "红蓝票",
            "单位名称（个人）",
            "征订人姓名",
            "商品名称",
            "份数",
            "单价",
            "总额",
            "付款方式",
        ]
    ].head(10)
)

# 查看付款方式有哪些种类
print("\n所有付款方式：")
print(df["付款方式"].value_counts())

# 对汇款进行分类汇总
remittance_df = df[df["付款方式"] == "汇款"]
print(f"\n汇款记录总数：{len(remittance_df)}")

# 按商品名称分类
classification_by_product = defaultdict(float)
for idx, row in remittance_df.iterrows():
    product = row["商品名称"]
    amount = row["总额"]
    if pd.notna(amount):
        classification_by_product[product] += amount

print("\n按商品名称分类的汇款总额：")
for product, total in sorted(classification_by_product.items(), key=lambda x: -x[1]):
    print(f"  {product}: {total:.2f} 元")

# 按征订人属性分类
classification_by_subscriber = defaultdict(float)
for idx, row in remittance_df.iterrows():
    attr = row["征订人属性"]
    amount = row["总额"]
    if pd.notna(amount) and pd.notna(attr):
        classification_by_subscriber[attr] += amount

print("\n按征订人属性分类的汇款总额：")
for attr, total in sorted(classification_by_subscriber.items(), key=lambda x: -x[1]):
    print(f"  {attr}: {total:.2f} 元")

# 计算总汇款
total_remittance = remittance_df["总额"].sum()
print(f"\n汇款总额计算结果：{total_remittance:.2f} 元")

# 验证所有付款方式总额
total_all = df["总额"].sum()
print(f"所有付款方式的总额：{total_all:.2f} 元")

# 检查Excel底部是否有总计
# 读取最后20行看看
print("\n最后20行数据（仅显示关键列）：")
last_rows = df[["开票日期", "总额", "付款方式"]].dropna(how="all").tail(30)
print(last_rows)

# 检查是否有汇总行
has_total = any(str(val).find("总计") != -1 for val in last_rows["开票日期"].dropna())
print(f"\n是否存在总计行：{has_total}")

# 如果存在总计，输出它
# 检查总额列是否有大数值
print(f"\n最后一行的总额值：{last_rows['总额'].iloc[-1]}")

# 列出所有20条汇款记录详情
print("\n所有20条汇款记录详情：")
remittance_details = remittance_df[
    ["单位名称（个人）", "征订人姓名", "征订人属性", "商品名称", "总额"]
]
print(remittance_details.to_string(index=False))

# 手动计算验证
manual_sum = remittance_df["总额"].sum()
print(f"\n二次验证 - 汇款总额：{manual_sum:.2f} 元")

# 计算每种付款方式的总额
print("\n===== 各种付款方式总额汇总 =====")
payment_methods = ["转账", "现金", "汇款", "扫码（中心账户）", "作废"]
for method in payment_methods:
    filtered = df[df["付款方式"] == method]
    total = filtered["总额"].sum()
    count = len(filtered)
    print(f"{method}: {count} 笔，总额 {total:.2f} 元")

# 包含NaN付款方式
unknown_df = df[df["付款方式"].isna()].dropna(subset=["总额"], how="all")
print(f"\n其他/未知付款方式（排除空行）总额：{unknown_df['总额'].sum():.2f} 元")
print(f"未知付款方式有效记录数：{len(unknown_df)} 条")

# 分析冲红记录
red_unknown = unknown_df[unknown_df["红蓝票"] == "红票"]
print(
    f"\n冲红记录（红票）：{len(red_unknown)} 条，扣除总额：{red_unknown['总额'].sum():.2f} 元"
)

# 分离出最后汇总行
last_total_row = unknown_df[unknown_df["总额"] > 2000000]
if len(last_total_row) > 0:
    last_total = last_total_row["总额"].iloc[0]
    print(f"\n表格末尾汇总行：总额 {last_total:.2f} 元（这不是交易记录，只是表格汇总）")
    # 排除汇总行后计算实际未知交易总额
    unknown_without_total = unknown_df[unknown_df["总额"] <= 2000000]
    print(
        f"排除汇总行后，实际未知交易总额：{unknown_without_total['总额'].sum():.2f} 元"
    )

print("\n未知付款方式主要记录详情：")
print(
    unknown_df[["开票日期", "红蓝票", "总额", "冲红状态"]]
    .head(20)
    .to_string(index=True)
)

# 重新计算有效交易总额（排除最后汇总行）
df_valid = df[~((df["付款方式"].isna()) & (df["总额"] > 2000000))]
print(f"\n===== 修正后的有效交易汇总 =====")
print(f"排除末尾汇总行后，所有有效交易总额：{df_valid['总额'].sum():.2f} 元")

payment_methods = ["转账", "现金", "汇款", "扫码（中心账户）", "作废"]
for method in payment_methods:
    filtered = df_valid[df_valid["付款方式"] == method]
    total = filtered["总额"].sum()
    count = len(filtered)
    print(f"{method}: {count} 笔，净额 {total:.2f} 元（含冲红扣除）")
