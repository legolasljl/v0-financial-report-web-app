#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
财务报表深度分析工具
分析中国平安(601318)和中国太保(601601)的财务数据
生成分析报告和对比图表
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import sys

# 文件路径配置
DATA_DIR = os.path.expanduser("~/v0-financial-report-web-app/data")
FILE_601318 = os.path.join(DATA_DIR, "SH601318_财务报表_2025-12-29.xlsx")
FILE_601601 = os.path.join(DATA_DIR, "SH601601_财务报表_2025-12-29.xlsx")
OUTPUT_COMPARISON = os.path.join(DATA_DIR, "财务对比分析报告.xlsx")


def parse_number(value):
    """解析数字，处理各种格式"""
    if pd.isna(value) or value == '' or value == '-' or value == '--':
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        # 移除逗号和空格
        cleaned = str(value).replace(',', '').replace(' ', '').replace('，', '')
        return float(cleaned)
    except:
        return None


def load_financial_data(file_path):
    """加载Excel文件中的三张财务报表"""
    print(f"正在加载: {file_path}")

    try:
        xl = pd.ExcelFile(file_path)
        sheets = xl.sheet_names
        print(f"  发现工作表: {sheets}")

        data = {}
        for sheet in sheets:
            df = pd.read_excel(file_path, sheet_name=sheet)
            # 第一列是项目名称，其余列是各期数据
            df.columns = ['项目'] + [str(c) for c in df.columns[1:]]
            data[sheet] = df

        return data
    except Exception as e:
        print(f"  加载失败: {e}")
        return None


def extract_value(df, item_name, period_idx=0):
    """从DataFrame中提取指定项目的值"""
    try:
        row = df[df['项目'].str.contains(item_name, na=False, regex=False)]
        if len(row) > 0:
            cols = [c for c in df.columns if c != '项目']
            if period_idx < len(cols):
                val = row.iloc[0][cols[period_idx]]
                return parse_number(val)
    except:
        pass
    return None


def calculate_financial_ratios(data, company_name):
    """计算财务分析指标"""
    print(f"\n正在分析 {company_name}...")

    results = {
        '公司': company_name,
        '分析指标': {}
    }

    # 确定报表名称（可能有不同的命名）
    balance_sheet = None
    income_sheet = None
    cashflow_sheet = None

    for sheet_name in data.keys():
        if '资产负债' in sheet_name:
            balance_sheet = data[sheet_name]
        elif '利润' in sheet_name:
            income_sheet = data[sheet_name]
        elif '现金' in sheet_name:
            cashflow_sheet = data[sheet_name]

    if balance_sheet is None or income_sheet is None:
        print(f"  警告: 无法找到所有报表")
        return results

    periods = [c for c in balance_sheet.columns if c != '项目']
    print(f"  报告期: {periods[:4]}")  # 显示前4个期间

    # === 盈利能力分析 ===
    ratios_by_period = []

    for i, period in enumerate(periods[:8]):  # 分析最近8个季度
        period_data = {'期间': period}

        # 从利润表提取
        revenue = extract_value(income_sheet, '营业总收入', i) or extract_value(income_sheet, '营业收入', i)
        operating_profit = extract_value(income_sheet, '营业利润', i)
        net_profit = extract_value(income_sheet, '净利润', i) or extract_value(income_sheet, '归属于母公司', i)
        total_profit = extract_value(income_sheet, '利润总额', i)

        # 从资产负债表提取
        total_assets = extract_value(balance_sheet, '资产总计', i) or extract_value(balance_sheet, '资产合计', i)
        total_equity = extract_value(balance_sheet, '所有者权益合计', i) or extract_value(balance_sheet, '股东权益合计', i)
        total_liab = extract_value(balance_sheet, '负债合计', i) or extract_value(balance_sheet, '负债总计', i)

        # 从现金流量表提取
        if cashflow_sheet is not None:
            operating_cashflow = extract_value(cashflow_sheet, '经营活动产生的现金流量净额', i)
            investing_cashflow = extract_value(cashflow_sheet, '投资活动产生的现金流量净额', i)
            financing_cashflow = extract_value(cashflow_sheet, '筹资活动产生的现金流量净额', i)
        else:
            operating_cashflow = investing_cashflow = financing_cashflow = None

        # 计算盈利能力指标
        if revenue and revenue > 0:
            if net_profit:
                period_data['净利率(%)'] = round(net_profit / revenue * 100, 2)
            if operating_profit:
                period_data['营业利润率(%)'] = round(operating_profit / revenue * 100, 2)

        period_data['营业收入(亿)'] = round(revenue / 1e8, 2) if revenue else None
        period_data['净利润(亿)'] = round(net_profit / 1e8, 2) if net_profit else None

        # ROE和ROA
        if total_equity and total_equity > 0 and net_profit:
            period_data['ROE(%)'] = round(net_profit / total_equity * 100, 2)
        if total_assets and total_assets > 0 and net_profit:
            period_data['ROA(%)'] = round(net_profit / total_assets * 100, 2)

        # 资产负债率
        if total_assets and total_assets > 0 and total_liab:
            period_data['资产负债率(%)'] = round(total_liab / total_assets * 100, 2)

        period_data['总资产(亿)'] = round(total_assets / 1e8, 2) if total_assets else None
        period_data['净资产(亿)'] = round(total_equity / 1e8, 2) if total_equity else None

        # 现金流
        if operating_cashflow:
            period_data['经营现金流(亿)'] = round(operating_cashflow / 1e8, 2)
        if net_profit and operating_cashflow:
            period_data['现金净利比'] = round(operating_cashflow / net_profit, 2) if net_profit != 0 else None

        ratios_by_period.append(period_data)

    results['分析指标'] = ratios_by_period

    # 计算增长率
    if len(ratios_by_period) >= 5:  # 需要至少5个季度来计算同比
        latest = ratios_by_period[0]
        yoy = ratios_by_period[4] if len(ratios_by_period) > 4 else None

        if yoy and latest.get('营业收入(亿)') and yoy.get('营业收入(亿)') and yoy.get('营业收入(亿)') > 0:
            results['营收同比增长(%)'] = round((latest['营业收入(亿)'] / yoy['营业收入(亿)'] - 1) * 100, 2)

        if yoy and latest.get('净利润(亿)') and yoy.get('净利润(亿)') and yoy.get('净利润(亿)') > 0:
            results['净利润同比增长(%)'] = round((latest['净利润(亿)'] / yoy['净利润(亿)'] - 1) * 100, 2)

    return results


def generate_insights(results_318, results_601):
    """生成深度洞察分析"""
    insights = []

    # 获取最新数据
    latest_318 = results_318['分析指标'][0] if results_318['分析指标'] else {}
    latest_601 = results_601['分析指标'][0] if results_601['分析指标'] else {}

    insights.append("=" * 60)
    insights.append("财务深度分析报告")
    insights.append("=" * 60)
    insights.append("")

    # 1. 规模对比
    insights.append("【一、公司规模对比】")
    assets_318 = latest_318.get('总资产(亿)')
    assets_601 = latest_601.get('总资产(亿)')
    if assets_318 and assets_601:
        insights.append(f"  中国平安总资产: {assets_318:,.0f} 亿元")
        insights.append(f"  中国太保总资产: {assets_601:,.0f} 亿元")
        insights.append(f"  → 平安资产规模是太保的 {assets_318/assets_601:.1f} 倍")
    insights.append("")

    # 2. 盈利能力对比
    insights.append("【二、盈利能力对比】")
    roe_318 = latest_318.get('ROE(%)')
    roe_601 = latest_601.get('ROE(%)')
    npm_318 = latest_318.get('净利率(%)')
    npm_601 = latest_601.get('净利率(%)')

    if roe_318 and roe_601:
        insights.append(f"  ROE(净资产收益率):")
        insights.append(f"    中国平安: {roe_318}%")
        insights.append(f"    中国太保: {roe_601}%")
        if roe_318 > roe_601:
            insights.append(f"    → 平安ROE更高，资本运用效率更优")
        else:
            insights.append(f"    → 太保ROE更高，资本运用效率更优")

    if npm_318 and npm_601:
        insights.append(f"  净利率:")
        insights.append(f"    中国平安: {npm_318}%")
        insights.append(f"    中国太保: {npm_601}%")
    insights.append("")

    # 3. 成长性对比
    insights.append("【三、成长性对比】")
    rev_growth_318 = results_318.get('营收同比增长(%)')
    rev_growth_601 = results_601.get('营收同比增长(%)')
    profit_growth_318 = results_318.get('净利润同比增长(%)')
    profit_growth_601 = results_601.get('净利润同比增长(%)')

    if rev_growth_318 is not None and rev_growth_601 is not None:
        insights.append(f"  营收同比增长:")
        insights.append(f"    中国平安: {rev_growth_318}%")
        insights.append(f"    中国太保: {rev_growth_601}%")

    if profit_growth_318 is not None and profit_growth_601 is not None:
        insights.append(f"  净利润同比增长:")
        insights.append(f"    中国平安: {profit_growth_318}%")
        insights.append(f"    中国太保: {profit_growth_601}%")
    insights.append("")

    # 4. 现金流质量
    insights.append("【四、现金流质量分析】")
    cf_ratio_318 = latest_318.get('现金净利比')
    cf_ratio_601 = latest_601.get('现金净利比')

    if cf_ratio_318 and cf_ratio_601:
        insights.append(f"  经营现金流/净利润:")
        insights.append(f"    中国平安: {cf_ratio_318}")
        insights.append(f"    中国太保: {cf_ratio_601}")
        insights.append(f"  → 该比率>1表示利润有真实现金支撑，质量较高")
    insights.append("")

    # 5. 风险指标
    insights.append("【五、财务风险指标】")
    debt_318 = latest_318.get('资产负债率(%)')
    debt_601 = latest_601.get('资产负债率(%)')

    if debt_318 and debt_601:
        insights.append(f"  资产负债率:")
        insights.append(f"    中国平安: {debt_318}%")
        insights.append(f"    中国太保: {debt_601}%")
        insights.append(f"  → 保险公司负债率通常较高(80%+)，属行业特性")
    insights.append("")

    # 6. 投资建议
    insights.append("【六、投资建议】")
    insights.append("")

    # 综合评分
    score_318 = 0
    score_601 = 0

    # ROE评分
    if roe_318 and roe_601:
        if roe_318 > roe_601:
            score_318 += 2
        else:
            score_601 += 2

    # 成长性评分
    if profit_growth_318 is not None and profit_growth_601 is not None:
        if profit_growth_318 > profit_growth_601:
            score_318 += 2
        else:
            score_601 += 2

    # 现金流评分
    if cf_ratio_318 and cf_ratio_601:
        if cf_ratio_318 > cf_ratio_601:
            score_318 += 1
        else:
            score_601 += 1

    insights.append(f"  综合评分:")
    insights.append(f"    中国平安: {score_318} 分")
    insights.append(f"    中国太保: {score_601} 分")
    insights.append("")

    if score_318 > score_601:
        insights.append("  ★ 结论: 中国平安(601318)近期投资价值更高")
        insights.append("  理由:")
        if roe_318 and roe_601 and roe_318 > roe_601:
            insights.append(f"    - ROE更高({roe_318}% vs {roe_601}%)，资本效率更优")
        if profit_growth_318 is not None and profit_growth_601 is not None and profit_growth_318 > profit_growth_601:
            insights.append(f"    - 净利润增速更快({profit_growth_318}% vs {profit_growth_601}%)")
    elif score_601 > score_318:
        insights.append("  ★ 结论: 中国太保(601601)近期投资价值更高")
        insights.append("  理由:")
        if roe_318 and roe_601 and roe_601 > roe_318:
            insights.append(f"    - ROE更高({roe_601}% vs {roe_318}%)，资本效率更优")
        if profit_growth_318 is not None and profit_growth_601 is not None and profit_growth_601 > profit_growth_318:
            insights.append(f"    - 净利润增速更快({profit_growth_601}% vs {profit_growth_318}%)")
    else:
        insights.append("  ★ 结论: 两家公司各有优势，建议均衡配置")

    insights.append("")
    insights.append("  ⚠️ 免责声明: 以上分析仅供参考，不构成投资建议。")
    insights.append("     投资有风险，入市需谨慎。")
    insights.append("")

    return insights


def add_analysis_sheet(file_path, results, company_name):
    """在Excel文件中添加财务分析表单"""
    print(f"\n正在为 {company_name} 添加分析表单...")

    try:
        wb = load_workbook(file_path)

        # 删除已存在的分析表
        if '财务分析' in wb.sheetnames:
            del wb['财务分析']

        ws = wb.create_sheet('财务分析', 0)  # 插入到最前面

        # 样式定义
        title_font = Font(bold=True, size=14)
        header_font = Font(bold=True, size=11)
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font_white = Font(bold=True, color="FFFFFF")

        # 标题
        ws['A1'] = f"{company_name} 财务深度分析"
        ws['A1'].font = title_font
        ws.merge_cells('A1:H1')

        # 分析指标表格
        if results['分析指标']:
            df = pd.DataFrame(results['分析指标'])

            # 写入表头
            row_num = 3
            for col_idx, col_name in enumerate(df.columns, 1):
                cell = ws.cell(row=row_num, column=col_idx, value=col_name)
                cell.font = header_font_white
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center')

            # 写入数据
            for r_idx, row in df.iterrows():
                row_num += 1
                for col_idx, value in enumerate(row, 1):
                    cell = ws.cell(row=row_num, column=col_idx, value=value)
                    cell.alignment = Alignment(horizontal='center')

            # 调整列宽
            for col_idx in range(1, len(df.columns) + 1):
                ws.column_dimensions[chr(64 + col_idx)].width = 15

        # 添加关键洞察
        insight_row = row_num + 3
        ws.cell(row=insight_row, column=1, value="【关键财务洞察】").font = Font(bold=True, size=12)

        insight_row += 1
        latest = results['分析指标'][0] if results['分析指标'] else {}

        insights_text = [
            f"最新报告期: {latest.get('期间', 'N/A')}",
            f"营业收入: {latest.get('营业收入(亿)', 'N/A')} 亿元",
            f"净利润: {latest.get('净利润(亿)', 'N/A')} 亿元",
            f"ROE: {latest.get('ROE(%)', 'N/A')}%",
            f"净利率: {latest.get('净利率(%)', 'N/A')}%",
            f"经营现金流: {latest.get('经营现金流(亿)', 'N/A')} 亿元",
        ]

        if results.get('营收同比增长(%)') is not None:
            insights_text.append(f"营收同比增长: {results['营收同比增长(%)']}%")
        if results.get('净利润同比增长(%)') is not None:
            insights_text.append(f"净利润同比增长: {results['净利润同比增长(%)']}%")

        for text in insights_text:
            ws.cell(row=insight_row, column=1, value=text)
            insight_row += 1

        wb.save(file_path)
        print(f"  已保存分析表单到: {file_path}")
        return True

    except Exception as e:
        print(f"  添加分析表单失败: {e}")
        return False


def create_comparison_report(results_318, results_601):
    """创建对比分析报告"""
    print(f"\n正在生成对比分析报告...")

    try:
        from openpyxl import Workbook
        wb = Workbook()

        # Sheet 1: 关键指标对比
        ws1 = wb.active
        ws1.title = "关键指标对比"

        # 样式
        title_font = Font(bold=True, size=14)
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        highlight_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

        # 标题
        ws1['A1'] = "中国平安 vs 中国太保 财务对比分析"
        ws1['A1'].font = title_font
        ws1.merge_cells('A1:D1')

        # 对比表格
        headers = ['指标', '中国平安(601318)', '中国太保(601601)', '优势方']
        for col, header in enumerate(headers, 1):
            cell = ws1.cell(row=3, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')

        latest_318 = results_318['分析指标'][0] if results_318['分析指标'] else {}
        latest_601 = results_601['分析指标'][0] if results_601['分析指标'] else {}

        comparison_data = [
            ('营业收入(亿)', latest_318.get('营业收入(亿)'), latest_601.get('营业收入(亿)'), 'higher'),
            ('净利润(亿)', latest_318.get('净利润(亿)'), latest_601.get('净利润(亿)'), 'higher'),
            ('总资产(亿)', latest_318.get('总资产(亿)'), latest_601.get('总资产(亿)'), 'higher'),
            ('净资产(亿)', latest_318.get('净资产(亿)'), latest_601.get('净资产(亿)'), 'higher'),
            ('ROE(%)', latest_318.get('ROE(%)'), latest_601.get('ROE(%)'), 'higher'),
            ('ROA(%)', latest_318.get('ROA(%)'), latest_601.get('ROA(%)'), 'higher'),
            ('净利率(%)', latest_318.get('净利率(%)'), latest_601.get('净利率(%)'), 'higher'),
            ('资产负债率(%)', latest_318.get('资产负债率(%)'), latest_601.get('资产负债率(%)'), 'lower'),
            ('经营现金流(亿)', latest_318.get('经营现金流(亿)'), latest_601.get('经营现金流(亿)'), 'higher'),
            ('营收同比增长(%)', results_318.get('营收同比增长(%)'), results_601.get('营收同比增长(%)'), 'higher'),
            ('净利润同比增长(%)', results_318.get('净利润同比增长(%)'), results_601.get('净利润同比增长(%)'), 'higher'),
        ]

        row = 4
        for metric, val_318, val_601, compare_type in comparison_data:
            ws1.cell(row=row, column=1, value=metric)
            ws1.cell(row=row, column=2, value=val_318)
            ws1.cell(row=row, column=3, value=val_601)

            # 判断优势方
            if val_318 is not None and val_601 is not None:
                if compare_type == 'higher':
                    winner = "平安" if val_318 > val_601 else ("太保" if val_601 > val_318 else "持平")
                else:
                    winner = "平安" if val_318 < val_601 else ("太保" if val_601 < val_318 else "持平")
                ws1.cell(row=row, column=4, value=winner)

                # 高亮优势方
                if winner == "平安":
                    ws1.cell(row=row, column=2).fill = highlight_fill
                elif winner == "太保":
                    ws1.cell(row=row, column=3).fill = highlight_fill
            else:
                ws1.cell(row=row, column=4, value="数据不足")

            row += 1

        # 调整列宽
        ws1.column_dimensions['A'].width = 20
        ws1.column_dimensions['B'].width = 18
        ws1.column_dimensions['C'].width = 18
        ws1.column_dimensions['D'].width = 12

        # Sheet 2: 深度洞察
        ws2 = wb.create_sheet("深度洞察分析")
        insights = generate_insights(results_318, results_601)

        for i, line in enumerate(insights, 1):
            ws2.cell(row=i, column=1, value=line)

        ws2.column_dimensions['A'].width = 70

        # Sheet 3: 趋势数据（用于图表）
        ws3 = wb.create_sheet("趋势数据")

        # 准备趋势数据
        ws3['A1'] = "期间"
        ws3['B1'] = "平安净利润(亿)"
        ws3['C1'] = "太保净利润(亿)"
        ws3['D1'] = "平安ROE(%)"
        ws3['E1'] = "太保ROE(%)"

        for col in ['A', 'B', 'C', 'D', 'E']:
            ws3[f'{col}1'].fill = header_fill
            ws3[f'{col}1'].font = header_font

        periods_318 = results_318['分析指标']
        periods_601 = results_601['分析指标']

        max_periods = min(len(periods_318), len(periods_601), 8)

        for i in range(max_periods):
            row = i + 2
            ws3.cell(row=row, column=1, value=periods_318[i].get('期间'))
            ws3.cell(row=row, column=2, value=periods_318[i].get('净利润(亿)'))
            ws3.cell(row=row, column=3, value=periods_601[i].get('净利润(亿)'))
            ws3.cell(row=row, column=4, value=periods_318[i].get('ROE(%)'))
            ws3.cell(row=row, column=5, value=periods_601[i].get('ROE(%)'))

        # 创建净利润对比图表
        if max_periods > 1:
            chart1 = BarChart()
            chart1.type = "col"
            chart1.grouping = "clustered"
            chart1.title = "净利润对比趋势(亿元)"
            chart1.y_axis.title = "净利润(亿)"

            data = Reference(ws3, min_col=2, min_row=1, max_col=3, max_row=max_periods + 1)
            cats = Reference(ws3, min_col=1, min_row=2, max_row=max_periods + 1)
            chart1.add_data(data, titles_from_data=True)
            chart1.set_categories(cats)
            chart1.shape = 4
            chart1.width = 15
            chart1.height = 10

            ws3.add_chart(chart1, "G2")

            # 创建ROE对比图表
            chart2 = LineChart()
            chart2.title = "ROE趋势对比(%)"
            chart2.y_axis.title = "ROE(%)"

            data2 = Reference(ws3, min_col=4, min_row=1, max_col=5, max_row=max_periods + 1)
            chart2.add_data(data2, titles_from_data=True)
            chart2.set_categories(cats)
            chart2.width = 15
            chart2.height = 10

            ws3.add_chart(chart2, "G20")

        # 保存文件
        wb.save(OUTPUT_COMPARISON)
        print(f"  对比分析报告已保存到: {OUTPUT_COMPARISON}")
        return True

    except Exception as e:
        print(f"  创建对比报告失败: {e}")
        import traceback
        traceback.print_exc()
        return False


def main():
    print("=" * 60)
    print("财务报表深度分析工具")
    print("=" * 60)

    # 检查文件是否存在
    if not os.path.exists(FILE_601318):
        print(f"错误: 找不到文件 {FILE_601318}")
        print(f"请确保文件存在于: {DATA_DIR}")
        sys.exit(1)

    if not os.path.exists(FILE_601601):
        print(f"错误: 找不到文件 {FILE_601601}")
        print(f"请确保文件存在于: {DATA_DIR}")
        sys.exit(1)

    # 加载数据
    data_318 = load_financial_data(FILE_601318)
    data_601 = load_financial_data(FILE_601601)

    if not data_318 or not data_601:
        print("错误: 无法加载财务数据")
        sys.exit(1)

    # 计算财务指标
    results_318 = calculate_financial_ratios(data_318, "中国平安")
    results_601 = calculate_financial_ratios(data_601, "中国太保")

    # 为每个文件添加分析表单
    add_analysis_sheet(FILE_601318, results_318, "中国平安")
    add_analysis_sheet(FILE_601601, results_601, "中国太保")

    # 创建对比分析报告
    create_comparison_report(results_318, results_601)

    # 打印深度洞察
    print("\n")
    insights = generate_insights(results_318, results_601)
    for line in insights:
        print(line)

    print("\n" + "=" * 60)
    print("分析完成！")
    print(f"1. 已在各Excel文件中添加'财务分析'表单")
    print(f"2. 对比分析报告: {OUTPUT_COMPARISON}")
    print("=" * 60)


if __name__ == "__main__":
    main()
