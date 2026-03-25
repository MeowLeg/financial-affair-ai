# encoding=utf-8
import pandas as pd
import os
import xlrd
from typing import Dict, List, Tuple

# 获取当前脚本所在目录
current_dir = os.path.dirname(os.path.abspath(__file__))

# 区县文件映射关系：区县名称 -> (文件名, sheet索引, 金额列索引, 发票号码列索引, 是否需要加前缀)
# 结构说明：
# - 普陀：发票号码列在索引2，总额列在索引10（不是11！）
# - 临城（新城）：需要合并所有sheet中的发票数据，发票号码在索引1，总额在索引10
districts = [
    {
        "name": "定海",
        "file": "2025年度两报征订发票和收款收据登记清单9.29（定海）.xls",
        "sheet_idx": 0,
        "invoice_col": 2,
        "amount_col": 11,
        "prefix": "",
    },
    {
        "name": "普陀",
        "file": "2025年度两报征订发票和收款收据登记清单10.31--何（普陀）.xls",
        "sheet_idx": 0,
        "invoice_col": 2,
        "amount_col": 10,
        "prefix": "24332000000",  # 需要加前缀
    },
    {
        "name": "临城",
        "file": "（对账版）2025年度两报征订发票和收款收据登记清单（新城）.xls",
        "sheet_idx": 0,
        "invoice_col": 1,
        "amount_col": 10,
        "prefix": "",
        "all_sheets": True,  # 需要读取所有sheet
    },
    {
        "name": "岱山",
        "file": "2025年度（岱山）.xlsx",
        "sheet_idx": 0,
        "invoice_col": 2,
        "amount_col": 11,
        "prefix": "",
        "all_sheets": False,
    },
    {
        "name": "嵊泗",
        "file": "2025年度两报征订发票和收款收据登记清单（嵊泗站）.xls",
        "sheet_idx": 0,
        "invoice_col": 2,
        "amount_col": 11,
        "prefix": "",
        "all_sheets": False,
    },
]

# 主文件
main_file = "日晚报开票清单2025年度(1).xls"


def read_district_invoices(district_info):
    """
    读取区县文件中的发票号码和金额
    返回字典: {发票号码: 金额}
    """
    file_path = os.path.join(current_dir, district_info["file"])
    sheet_idx = district_info["sheet_idx"]
    prefix = district_info["prefix"]
    filename = district_info["file"]
    invoice_col = district_info["invoice_col"]
    amount_col = district_info["amount_col"]
    need_all_sheets = district_info.get("all_sheets", False)

    print(f"\n正在读取 {district_info['name']} 文件: {filename}")
    print(
        f"  配置: 发票号码列索引={invoice_col}, 金额列索引={amount_col}, 需要读取所有sheet={need_all_sheets}, 前缀='{prefix}'"
    )

    result = {}
    count = 0
    invalid = 0

    if filename.lower().endswith(".xlsx"):
        # xlsx格式
        xl = pd.ExcelFile(file_path)
        sheet_indices = range(len(xl.sheet_names)) if need_all_sheets else [sheet_idx]
        for sheet_idx_cur in sheet_indices:
            print(
                f"    读取Sheet索引 {sheet_idx_cur}, 名称={xl.sheet_names[sheet_idx_cur]}"
            )
            df_original = pd.read_excel(
                file_path, sheet_name=sheet_idx_cur, header=None
            )
            visible_rows = df_original.values.tolist()

            # 跳过标题行，如果第一行包含"登记清单"
            if len(visible_rows) > 0:
                first_row_str = (
                    str(visible_rows[0][0]) if len(visible_rows[0]) > 0 else ""
                )
                if "登记清单" in first_row_str:
                    # 第1行是列名，从第2行开始
                    header_row = visible_rows[1] if len(visible_rows) > 1 else []
                    visible_rows = visible_rows[2:]
                    print(f"    检测到标题行在第0行，从第2行开始读取")
                else:
                    header_row = (
                        list(range(len(visible_rows[0])))
                        if len(visible_rows) > 0
                        else []
                    )
            else:
                continue

            # 创建DataFrame
            df_cur = pd.DataFrame(visible_rows, columns=header_row)
            df_cur.columns = list(range(len(df_cur.columns)))

            # 提取数据
            cnt, inv = extract_invoices_from_df(df_cur, invoice_col, amount_col, prefix)
            result.update(cnt)
            count += len(cnt)
            invalid += inv
        print(f"  读取完成，共 {count} 条有效发票记录，{invalid} 条无效记录")
        return result

    else:
        # xls格式，使用xlrd读取
        wb = xlrd.open_workbook(file_path, on_demand=True)
        sheet_indices = range(len(wb.sheets())) if need_all_sheets else [sheet_idx]
        for sheet_idx_cur in sheet_indices:
            sh = wb.sheet_by_index(sheet_idx_cur)
            sheet_name = wb.sheet_names()[sheet_idx_cur]
            print(f"    读取Sheet索引 {sheet_idx_cur}, 名称={sheet_name}")

            # 获取所有行
            visible_rows = []
            header_row = None

            for row_idx in range(sh.nrows):
                row_values = sh.row_values(row_idx)
                visible_rows.append(row_values)

            # 跳过标题行，如果第一行包含"登记清单"
            if len(visible_rows) > 0:
                first_row_str = (
                    str(visible_rows[0][0]) if len(visible_rows[0]) > 0 else ""
                )
                first_row_second_str = (
                    str(visible_rows[0][1]) if len(visible_rows[0]) > 1 else ""
                )
                if "登记清单" in first_row_str or "登记清单" in first_row_second_str:
                    # 第1行是列名，从第2行开始
                    header_row = visible_rows[1] if len(visible_rows) > 1 else []
                    visible_rows = visible_rows[2:]
                    print(f"    检测到标题行在第0行，从第2行开始读取")
                else:
                    if len(visible_rows) > 0:
                        header_row = list(range(len(visible_rows[0])))
                    else:
                        continue

            # 创建DataFrame
            df_cur = pd.DataFrame(visible_rows, columns=header_row)
            df_cur.columns = list(range(len(df_cur.columns)))

            # 提取数据
            cnt, inv = extract_invoices_from_df(df_cur, invoice_col, amount_col, prefix)
            result.update(cnt)
            count += len(cnt)
            invalid += inv

        print(f"  读取完成，共 {count} 条有效发票记录，{invalid} 条无效记录")
        return result


def extract_invoices_from_df(df, invoice_col, amount_col, prefix):
    """
    从DataFrame中提取发票号码和金额
    返回: (字典{发票号: 金额}, 无效条数)
    """
    result = {}
    invalid = 0
    for idx, row in df.iterrows():
        # 获取发票号码和金额
        if invoice_col >= len(df.columns):
            continue
        invoice_num = row[invoice_col]
        if amount_col >= len(df.columns):
            continue
        amount = row[amount_col]

        # 跳过空发票号码
        if pd.isna(invoice_num):
            continue
        invoice_str = str(invoice_num).strip()
        if invoice_str == "":
            continue
        if invoice_str.lower() in ["nan", "none", "未开票"]:
            continue

        # 转换发票号码为字符串，去除空格
        invoice_num_str = invoice_str

        # 处理数值型发票号码（去除小数点后0）
        if invoice_num_str.endswith(".0"):
            invoice_num_str = invoice_num_str[:-2]

        # 添加前缀（如果需要）：只在发票号码长度不足 20 位时添加前缀
        if prefix:
            # 如果发票号码长度不足 20 位才添加前缀
            if len(invoice_num_str) < 20:
                invoice_num_str = prefix + invoice_num_str
            # 如果已经是 20 位，不需要重复添加

        # 转换金额为数值
        try:
            amount_val = float(pd.to_numeric(amount, errors="coerce"))
        except:
            invalid += 1
            continue

        if pd.isna(amount_val):
            continue

        # 对于拆分的行，合并金额（同一个发票号可能对应多个行，相加）
        if invoice_num_str in result:
            result[invoice_num_str] += amount_val
        else:
            result[invoice_num_str] = amount_val

    return result, invalid


def read_main_file() -> Dict[str, Dict[str, float]]:
    """
    读取主文件，按地区sheet提取数电票号码和金额
    返回字典: {地区名称: {数电票号码: 金额}}
    """
    main_path = os.path.join(current_dir, main_file)
    print(f"\n正在读取主文件: {main_file}")

    xl = pd.ExcelFile(main_path)
    result = {}

    for sheet_name in xl.sheet_names:
        if sheet_name == "汇总":
            continue  # 跳过汇总sheet

        print(f"\n  读取Sheet: {sheet_name}")
        df = pd.read_excel(xl, sheet_name=sheet_name)

        print(f"    形状: {df.shape}")
        print(f"    列名: {list(df.columns)}")

        # 查看第一行数据，确认数电票号码和金额列位置
        if not df.empty:
            print(f"\n    前5行数据:")
            print(df.head().to_string())

        # 查找数电票号码列和金额列
        invoice_col = None
        amount_col = None

        # 直接查找数电票号码列
        for col in df.columns:
            col_str = str(col)
            if "数电票号码" in col_str:
                invoice_col = col
            if "价税合计" in col_str:
                amount_col = col

        if invoice_col is None:
            print(f"    警告: 未找到数电票号码列，跳过该sheet")
            continue

        if amount_col is None:
            print(f"    警告: 未找到价税合计金额列，跳过该sheet")
            continue

        print(f"    确定: 数电票号码列 = {invoice_col}, 金额列 = {amount_col}")

        # 提取数据
        district_data = {}
        count = 0
        invalid = 0

        for idx, row in df.iterrows():
            invoice_num = row[invoice_col]
            amount = row[amount_col]

            if pd.isna(invoice_num) or str(invoice_num).strip() == "":
                continue

            # 转换发票号码为字符串
            invoice_num_str = str(invoice_num).strip()
            if invoice_num_str.endswith(".0"):
                invoice_num_str = invoice_num_str[:-2]

            # 转换金额为数值
            try:
                amount_val = float(pd.to_numeric(amount, errors="coerce"))
            except:
                invalid += 1
                continue

            if pd.isna(amount_val):
                continue

            # 如果同一个号码存在多个条目，合并金额
            if invoice_num_str in district_data:
                district_data[invoice_num_str] += amount_val
            else:
                district_data[invoice_num_str] = amount_val
            count += 1

        print(f"    读取完成，共 {count} 条有效记录，{invalid} 条无效记录")
        result[sheet_name] = district_data

    return result


def compare_district(
    district_name: str,
    district_invoices: Dict[str, float],
    main_invoices: Dict[str, float],
) -> Tuple[List[Dict], List[Dict], float, float]:
    """
    对比区县发票和主文件中的发票
    返回:
        - 金额不匹配列表
        - 找不到列表
        - 金额不匹配总差额
        - 找不到总金额
    """
    print(f"\n对比 {district_name}...")
    amount_mismatch = []
    not_found = []
    total_mismatch_diff = 0.0
    total_not_found_amount = 0.0

    for invoice_num, district_amount in district_invoices.items():
        if invoice_num not in main_invoices:
            not_found.append(
                {
                    "invoice_num": invoice_num,
                    "district_amount": district_amount,
                }
            )
            total_not_found_amount += district_amount
            continue

        main_amount = main_invoices[invoice_num]
        # 比较金额，允许0.01误差
        if abs(district_amount - main_amount) > 0.01:
            diff = district_amount - main_amount
            amount_mismatch.append(
                {
                    "invoice_num": invoice_num,
                    "district_amount": district_amount,
                    "main_amount": main_amount,
                    "diff": diff,
                }
            )
            total_mismatch_diff += diff

    print(f"  总发票数: {len(district_invoices)}")
    print(f"  金额不匹配: {len(amount_mismatch)}")
    print(f"  找不到: {len(not_found)}")

    return amount_mismatch, not_found, total_mismatch_diff, total_not_found_amount


def main():
    # 1. 读取主文件
    main_data = read_main_file()
    print(f"\n主文件读取完成，共 {len(main_data)} 个地区: {list(main_data.keys())}")

    # 2. 对比每个区县
    all_results = []

    for district in districts:
        district_name = district["name"]

        # 检查主文件是否有对应sheet
        if district_name not in main_data:
            print(
                f"\n警告: 主文件中没有找到 {district_name} 的sheet，跳过该地区。现有sheet: {list(main_data.keys())}"
            )
            continue

        # 读取区县发票
        district_invoices = read_district_invoices(district)

        # 对比
        mismatch, not_found, total_mismatch_diff, total_not_found_amount = (
            compare_district(district_name, district_invoices, main_data[district_name])
        )

        all_results.append(
            {
                "district": district_name,
                "mismatch": mismatch,
                "not_found": not_found,
                "total": len(district_invoices),
                "total_mismatch_diff": total_mismatch_diff,
                "total_not_found_amount": total_not_found_amount,
            }
        )

    # 3. 生成报告
    report = "# 发票号码对比结果\n\n"
    report += "对比说明：将各区县文件中的「发票号码」与「日晚报开票清单2025年度(1).xls」对应地区sheet中的「数电票号码」进行对比，找出：\n"
    report += "- 号码相同但金额对不上的条目\n"
    report += "- 区县有但是主文件找不到的条目\n"
    report += "\n---\n\n"

    # 统计汇总
    total_district = 0
    total_invoices = 0
    total_mismatch = 0
    total_not_found = 0
    grand_total_mismatch_diff = 0.0
    grand_total_not_found_amount = 0.0

    for res in all_results:
        total_district += 1
        total_invoices += res["total"]
        total_mismatch += len(res["mismatch"])
        total_not_found += len(res["not_found"])
        grand_total_mismatch_diff += res["total_mismatch_diff"]
        grand_total_not_found_amount += res["total_not_found_amount"]

    report += "## 汇总统计\n\n"
    report += f"- 对比地区数: {total_district}\n"
    report += f"- 区县总发票数: {total_invoices}\n"
    report += f"- 金额不匹配条数: **{total_mismatch}**\n"
    report += f"- 金额不匹配总差额: **{grand_total_mismatch_diff:,.2f} 元**\n"
    report += f"- 找不到条数: **{total_not_found}**\n"
    report += f"- 找不到总金额: **{grand_total_not_found_amount:,.2f} 元**\n\n"

    # 详细结果
    for res in all_results:
        district = res["district"]
        mismatch = res["mismatch"]
        not_found = res["not_found"]

        report += f"## {district}\n\n"
        report += f"- 区县总发票数: {res['total']}\n"
        report += f"- 金额不匹配: {len(mismatch)}\n"
        if len(mismatch) > 0:
            report += f"- 金额不匹配总差额: **{res['total_mismatch_diff']:,.2f} 元**\n"
        report += f"- 找不到: {len(not_found)}\n"
        if len(not_found) > 0:
            report += f"- 找不到总金额: **{res['total_not_found_amount']:,.2f} 元**\n"
        report += "\n"

        if len(mismatch) > 0:
            report += "### 金额不匹配详情\n\n"
            report += "| 发票号码 | 区县金额(元) | 主文件金额(元) | 差额(元) |\n"
            report += "|----------|-------------|---------------|----------|\n"
            for item in mismatch:
                diff_str = (
                    f"+{item['diff']:.2f}"
                    if item["diff"] > 0
                    else f"{item['diff']:.2f}"
                )
                report += f"| {item['invoice_num']} | {item['district_amount']:.2f} | {item['main_amount']:.2f} | {diff_str} |\n"
            report += "\n"

        if len(not_found) > 0:
            report += "### 找不到详情（区县存在但主文件不存在）\n\n"
            report += "| 发票号码 | 区县金额(元) |\n"
            report += "|----------|-------------|\n"
            for item in not_found:
                report += f"| {item['invoice_num']} | {item['district_amount']:.2f} |\n"
            report += "\n"

        report += "---\n\n"

    # 添加生成信息
    from datetime import datetime

    now = datetime.now()
    report += f"\n*生成时间: {now.strftime('%Y年%m月%d日 %H:%M:%S')}*"

    # 保存报告
    output_path = os.path.join(current_dir, "发票号码对比结果.md")
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(report)

    print(f"\n\n对比完成！报告已保存到: {output_path}")
    print("\n=== 最终汇总 ===")
    print(f"对比地区数: {total_district}")
    print(f"区县总发票数: {total_invoices}")
    print(f"金额不匹配条数: {total_mismatch}")
    print(f"找不到条数: {total_not_found}")
    print("================\n")


if __name__ == "__main__":
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", None)
    main()
