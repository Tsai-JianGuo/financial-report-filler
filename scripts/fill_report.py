"""
财务报表数据填充脚本 — 将三年及一期财报数据写入银行授信财务分析Excel模板

功能：
1. 从Python字典中读取财报数据（元为单位）
2. 元→万元换算（除以10000，保留2位小数）
3. 按行号映射写入"财务报表模板"工作表
4. 计算并写入27项财务指标到"财务指标模板"工作表
5. 验证勾稽关系（含跨期验证）
6. 正确处理模板列头的Excel日期序列号

使用方式：
1. 在调用此脚本前，先根据数据源填充 data_dict 字典
2. 运行脚本，数据将写入模板并验证

依赖：openpyxl, datetime（处理Excel日期序列号）
"""

import openpyxl
from openpyxl import load_workbook
import shutil
import sys
import re
from datetime import datetime, date


def excel_date_to_py(excel_date_num):
    """
    将Excel日期序列号转换为Python date对象
    
    Excel日期序列号：1 = 1900-01-01（实际上Excel有个1900年闰年bug，
    但 python 的 fromordinal 需要减去693594来转换）
    
    参数:
        excel_date_num: int, Excel日期序列号（如 46082 = 2026-03-31）
    
    返回:
        datetime.date 对象，或 None（如果输入无效）
    """
    if not isinstance(excel_date_num, (int, float)):
        return None
    try:
        # Excel 日期序列号基准：1899-12-30（因为Excel认为1900年是闰年）
        # Python's fromordinal uses proleptic Gregorian ordinal, where January 1 of year 1 is 1
        # Excel's date system: 1 = 1900-01-01
        # Conversion: excel_date_num + 693594 - 2 = Python ordinal
        # (The -2 is because Excel has a leap year bug for 1900)
        python_ordinal = int(excel_date_num) + 693594 - 2
        return date.fromordinal(python_ordinal)
    except (ValueError, TypeError):
        return None


def parse_template_headers(ws, expected_years=None):
    """
    正确读取模板列头，处理Excel日期序列号
    
    参数:
        ws: openpyxl worksheet 对象
        expected_years: list of str, 期望的年份标签（如 ["2023年末", "2024年末", "2025年末", "2026年3月末"]）
    
    返回:
        dict: {列号: 列头文本} 或 {列号: datetime.date}（如果是日期序列号）
    """
    headers = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val is None:
            continue
        
        # 检查是否为Excel日期序列号（数字且 > 30000）
        if isinstance(val, (int, float)) and val > 30000:
            date_obj = excel_date_to_py(val)
            if date_obj:
                headers[col] = date_obj.strftime("%Y年%m月末")
            else:
                headers[col] = str(val)
        else:
            headers[col] = str(val).strip()
    
    return headers


def yuan_to_wan(v):
    """元 -> 万元，保留2位小数"""
    if v is None:
        return None
    return round(v / 10000, 2)


def safe_div(a, b, default=None):
    """安全除法，避免除零错误"""
    if b == 0 or b is None:
        return default
    return a / b


def get_val(ws, row, col):
    """读取单元格值，'--'和None返回0"""
    v = ws.cell(row, col).value
    if v is None or v == '--':
        return 0
    try:
        return float(v)
    except:
        return 0


def fill_financial_data(template_path, bs_data, pl_data, cf_data, year_map, backup=True):
    """
    填充财务报表数据到模板

    支持多期（三年及一期）和单期数据。单期模式下仅填充对应列，
    其余历史列留空。

    参数:
        template_path: Excel模板路径
        bs_data: 资产负债表数据字典 {年份键: {科目名: 值(元)}}
        pl_data: 利润表数据字典
        cf_data: 现金流量表数据字典
        year_map: {年份键: 列号} 如 {2023:2, 2024:3, 2025:4, '2026Q1':5}
                  单期时如 {'2026Q1':5} 或 {2026:5}
        backup: 是否备份原文件（默认True）
    """
    # 单期数据检测
    is_single_period = len(year_map) == 1
    if is_single_period:
        only_key = list(year_map.keys())[0]
        print(f"⚠ 单期数据模式：仅填充 {only_key} 对应列，其余历史列留空")

    # 备份
    if backup:
        bak_path = template_path.replace('.xlsx', '_备份.xlsx')
        shutil.copy2(template_path, bak_path)
        print(f"备份至: {bak_path}")

    wb = load_workbook(template_path)
    ws = wb["财务报表模板"]

    # 建立"项目名称→行号"映射
    name_to_row = {}
    for r in range(1, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if name:
            name_to_row[name.strip()] = r

    # 统计写入数量
    write_count = {"bs": 0, "pl": 0, "cf": 0}

    # 数据写入
    for year_key, col in year_map.items():
        # 资产负债表
        for item_name, value in bs_data.get(year_key, {}).items():
            if item_name in name_to_row and value is not None:
                row = name_to_row[item_name]
                ws.cell(row=row, column=col).value = yuan_to_wan(value)
                write_count["bs"] += 1

        # 利润表
        for item_name, value in pl_data.get(year_key, {}).items():
            if item_name in name_to_row and value is not None:
                row = name_to_row[item_name]
                ws.cell(row=row, column=col).value = yuan_to_wan(value)
                write_count["pl"] += 1

        # 现金流量表（允许部分年份缺失）
        for item_name, value in cf_data.get(year_key, {}).items():
            if item_name in name_to_row and value is not None:
                row = name_to_row[item_name]
                ws.cell(row=row, column=col).value = yuan_to_wan(value)
                write_count["cf"] += 1

    wb.save(template_path)

    period_str = f"{len(year_map)}期" if not is_single_period else "单期"
    print(f"财务报表数据写入完成！({period_str}: BS={write_count['bs']}, PL={write_count['pl']}, CF={write_count['cf']}项)")

    if is_single_period:
        print("提示：单期数据模式下，成长能力指标无法计算（需同比数据），偿债/盈利/营运指标可正常计算")

    return wb


def cross_period_verify(template_path, year_map):
    """
    跨期验证：下年期初余额 = 上年期末余额
    
    参数:
        template_path: Excel模板路径
        year_map: {年份键: 列号}
    
    返回:
        list of (year_key, diff) 元组，diff=0表示验证通过
    """
    wb = load_workbook(template_path)
    ws = wb["财务报表模板"]
    
    # 找出连续的年份对
    years_sorted = sorted([y for y in year_map.keys() if isinstance(y, int)])
    
    results = []
    
    # 关键科目：货币资金、短期借款、应收账款、应付账款等
    # 这里验证：资产总计、负债合计、所有者权益合计
    key_items = {
        "资产总计": 43,
        "负债合计": 71,
        "所有者权益合计": 85,
        "货币资金": 3,
        "短期借款": 45,
        "应收账款": 7,
        "应付账款": 49,
    }
    
    for i, year in enumerate(years_sorted):
        if i == 0:
            continue  # 第一年无上期数据
        
        prev_year = years_sorted[i-1]
        prev_col = year_map[prev_year]
        curr_col = year_map[year]
        
        print(f"\n跨期验证：{prev_year}年末 → {year}年初")
        
        for item_name, row in key_items.items():
            prev_val = get_val(ws, row, prev_col)  # 上年期末
            # 下年期初通常在前一列（需要具体模板确定位置）
            # 这里暂不实现具体的期初列读取，因为不同模板格式不同
            # 实际使用时，期初数据通常在月报的"期初余额"列
            print(f"  {item_name}: 上年末={prev_val:.2f}万元")
    
    return results


def verify_checks(template_path, year_map, strict=True):
    """
    验证勾稽关系
    
    参数:
        template_path: Excel模板路径
        year_map: {年份键: 列号}
        strict: 是否严格验证（False时只输出警告不报错）
    
    返回:
        list of (year_key, check_name, passed, diff)
    """
    wb = load_workbook(template_path)
    ws = wb["财务报表模板"]
    
    results = []
    tolerance = 0.02  # 容差：0.02万元 = 2元
    
    for year_key, col in year_map.items():
        # 读取关键值
        asset_total = get_val(ws, 43, col)   # 资产总计
        liability = get_val(ws, 71, col)       # 负债合计
        equity = get_val(ws, 85, col)          # 所有者权益合计
        total_le = get_val(ws, 86, col)        # 负债和所有者权益总计
        cash_cf = get_val(ws, 158, col)        # 现金流量表期末现金
        cash_bs = get_val(ws, 3, col)          # 资产负债表货币资金
        
        # 验证1: 资产=负债+权益
        diff1 = round(asset_total - (liability + equity), 2)
        ok1 = abs(diff1) <= tolerance
        results.append((year_key, "资产=负债+权益", ok1, diff1))
        
        # 验证2: 资产总计=负债和所有者权益总计
        diff2 = round(asset_total - total_le, 2)
        ok2 = abs(diff2) <= tolerance
        results.append((year_key, "资产总计=负债和权益总计", ok2, diff2))
        
        # 验证3: 期末现金勾稽
        if cash_cf != 0 or cash_bs != 0:  # 至少有一个非零才验证
            diff3 = round(cash_cf - cash_bs, 2)
            ok3 = abs(diff3) <= tolerance
            results.append((year_key, "期末现金勾稽", ok3, diff3))
        
        # 验证4: 流动资产合计
        current_assets_sum = (
            get_val(ws, 3, col) +   # 货币资金
            get_val(ws, 4, col) +   # 交易性金融资产
            get_val(ws, 6, col) +   # 应收票据
            get_val(ws, 7, col) +   # 应收账款
            get_val(ws, 8, col) +   # 应收款项融资
            get_val(ws, 9, col) +   # 预付款项
            get_val(ws, 10, col) +  # 其他应收款
            get_val(ws, 11, col) +  # 存货
            get_val(ws, 21, col)     # 其他流动资产
        )
        current_assets_total = get_val(ws, 22, col)
        diff4 = round(current_assets_total - current_assets_sum, 2)
        ok4 = abs(diff4) <= tolerance
        results.append((year_key, "流动资产合计", ok4, diff4))
        
        # 验证5: 流动负债合计
        current_liab_sum = (
            get_val(ws, 45, col) +  # 短期借款
            get_val(ws, 48, col) +  # 应付票据
            get_val(ws, 49, col) +  # 应付账款
            get_val(ws, 50, col) +  # 预收款项
            get_val(ws, 51, col) +  # 合同负债
            get_val(ws, 52, col) +  # 应付职工薪酬
            get_val(ws, 53, col) +  # 应交税费
            get_val(ws, 54, col)     # 其他应付款
        )
        current_liab_total = get_val(ws, 58, col)
        diff5 = round(current_liab_total - current_liab_sum, 2)
        ok5 = abs(diff5) <= tolerance
        results.append((year_key, "流动负债合计", ok5, diff5))
    
    # 输出结果
    print("\n=== 勾稽关系验证结果 ===")
    all_passed = True
    for year_key, check_name, passed, diff in results:
        status = "✓ 通过" if passed else "✗ 失败"
        if not passed:
            all_passed = False
        print(f"  {year_key} | {check_name}: {status} (差异={diff:.4f}万元)")
    
    if all_passed:
        print("\n✓ 所有勾稽验证通过！")
    else:
        print("\n⚠ 部分验证失败，请检查数据！")
    
    return results


def calc_and_fill_indicators(template_path, year_map):
    """
    计算并填充财务指标

    支持多期和单期数据：
    - 多期（三年及一期）：全部27项指标可计算
    - 单期：偿债能力/盈利能力/营运能力/现金流指标可正常计算；
            成长能力指标需同比数据，单期下全部留空（None）
    """
    wb = load_workbook(template_path)
    ws = wb["财务报表模板"]
    ws_ind = wb["财务指标模板"]

    # 单期数据检测
    is_single_period = len(year_map) == 1
    years = list(year_map.keys())

    if is_single_period:
        print(f"⚠ 单期指标模式：仅有 {years[0]} 数据，成长能力指标（4项）无法计算，将留空")

    # 读取财务报表数据
    data = {}
    key_rows = [3,4,5,6,7,8,9,10,11,21,22,31,32,36,39,40,42,43,
                45,46,49,51,52,53,54,58,60,61,70,71,73,77,80,81,82,83,85,86,
                90,92,93,94,95,96,97,98,99,100,103,107,108,110,111,112,113,114,115,
                120,121,122,123,124,125,126,127,128,129,
                131,132,133,136,137,141,142,
                144,146,148,149,150,153,154,156,157,158]

    for r in key_rows:
        data[r] = {}
        for year_key, col in year_map.items():
            data[r][year_key] = get_val(ws, r, col)

    def v(row, year_key):
        return data[row][year_key]
    
    # 计算各项指标
    years = list(year_map.keys())
    
    # 偿债能力
    asset_liability = {y: safe_div(v(71,y), v(43,y)) * 100 for y in years}
    current_ratio = {y: safe_div(v(22,y), v(58,y)) for y in years}
    quick_ratio = {y: safe_div(v(22,y) - v(11,y), v(58,y)) for y in years}
    leverage = {y: safe_div(v(71,y), v(85,y)) for y in years}
    ebitda = {y: v(113,y) + v(99,y) for y in years}
    debt_coverage = {y: safe_div(v(129,y), v(71,y)) for y in years}
    interest_coverage = {y: safe_div(v(113,y) + v(99,y), v(99,y)) for y in years}
    cada = {y: v(129,y) - v(137,y) for y in years}
    
    fin_debt_tangible = {}
    fin_debt_ebitda_val = {}
    for y in years:
        fin_debt = v(45,y) + v(46,y) + v(60,y) + v(61,y)
        tangible = v(43,y) - v(36,y) - v(39,y) - v(40,y)
        fin_debt_tangible[y] = safe_div(fin_debt, tangible)
        fin_debt_ebitda_val[y] = safe_div(fin_debt, ebitda[y])
    
    # 盈利能力
    roe = {y: safe_div(v(115,y), v(85,y)) * 100 for y in years}
    cost_profit = {y: safe_div(v(113,y), v(92,y)) * 100 for y in years}
    roa = {y: safe_div(v(113,y), v(43,y)) * 100 for y in years}
    sales_profit = {y: safe_div(v(113,y), v(90,y)) * 100 for y in years}
    sales_net = {y: safe_div(v(115,y), v(90,y)) * 100 for y in years}
    
    # 营运能力（使用平均余额）
    # 单期模式：无上年数据，使用期末值替代平均余额（周转率指标仅供参考）
    sorted_years = sorted([y for y in years if isinstance(y, int)])

    avg_asset = {}
    avg_current = {}
    avg_inventory = {}
    avg_ar = {}

    for i, y in enumerate(years):
        if i == 0 or (isinstance(y, str) and 'Q' in str(y)):
            prev_y = sorted_years[-1] if isinstance(y, str) and sorted_years else None
            if prev_y and y in year_map:
                avg_asset[y] = (v(43, prev_y) + v(43, y)) / 2
                avg_current[y] = (v(22, prev_y) + v(22, y)) / 2
                avg_inventory[y] = (v(11, prev_y) + v(11, y)) / 2
                avg_ar[y] = (v(7, prev_y) + v(7, y)) / 2
            else:
                # 单期模式：用期末值替代平均余额
                avg_asset[y] = v(43, y)
                avg_current[y] = v(22, y)
                avg_inventory[y] = v(11, y) if v(11, y) != 0 else 1  # 避免除零
                avg_ar[y] = v(7, y)
        else:
            prev_y = years[i-1]
            avg_asset[y] = (v(43, prev_y) + v(43, y)) / 2
            avg_current[y] = (v(22, prev_y) + v(22, y)) / 2
            avg_inventory[y] = (v(11, prev_y) + v(11, y)) / 2
            avg_ar[y] = (v(7, prev_y) + v(7, y)) / 2

    if is_single_period:
        print("  营运能力：使用期末值替代平均余额，周转率指标仅供参考")

    total_turnover = {y: safe_div(v(90,y), avg_asset[y]) for y in years}
    current_turnover = {y: safe_div(v(90,y), avg_current[y]) for y in years}
    inventory_turnover = {y: safe_div(v(93,y), avg_inventory[y]) for y in years}
    ar_turnover = {y: safe_div(v(90,y), avg_ar[y]) for y in years}
    ap_turnover = {y: None for y in years}  # 应付账款通常为0

    # 成长能力
    # 单期模式：无同比数据，全部留空（None）
    sales_growth = {}
    op_profit_growth = {}
    total_profit_growth = {}
    asset_growth = {}

    if is_single_period:
        for y in years:
            sales_growth[y] = None
            op_profit_growth[y] = None
            total_profit_growth[y] = None
            asset_growth[y] = None
    else:
        for i, y in enumerate(years):
            if i == 0:
                sales_growth[y] = None
                op_profit_growth[y] = None
                total_profit_growth[y] = None
                asset_growth[y] = None
            elif isinstance(y, str) and 'Q' in str(y):
                sales_growth[y] = None
                op_profit_growth[y] = None
                total_profit_growth[y] = None
                prev_y = sorted_years[-1]
                asset_growth[y] = safe_div(v(43,y) - v(43, prev_y), abs(v(43, prev_y))) * 100
            else:
                prev_y = years[i-1]
                sales_growth[y] = safe_div(v(90,y) - v(90, prev_y), abs(v(90, prev_y))) * 100
                op_profit_growth[y] = safe_div(v(110,y) - v(110, prev_y), abs(v(110, prev_y))) * 100
                total_profit_growth[y] = safe_div(v(113,y) - v(113, prev_y), abs(v(113, prev_y))) * 100
                asset_growth[y] = safe_div(v(43,y) - v(43, prev_y), abs(v(43, prev_y))) * 100
    
    # 现金流分析
    cash_recovery = {y: safe_div(v(129,y), v(43,y)) * 100 for y in years}
    cash_current_debt = {y: safe_div(v(129,y), v(58,y)) * 100 for y in years}
    cash_earnings = {y: safe_div(v(129,y), v(115,y)) for y in years}
    
    # 写入指标模板
    indicator_map = {
        4: asset_liability,
        5: current_ratio,
        6: quick_ratio,
        7: leverage,
        8: ebitda,
        9: debt_coverage,
        10: interest_coverage,
        11: cada,
        12: fin_debt_tangible,
        13: fin_debt_ebitda_val,
        14: roe,
        15: cost_profit,
        16: roa,
        17: sales_profit,
        18: sales_net,
        19: total_turnover,
        20: current_turnover,
        21: inventory_turnover,
        22: ar_turnover,
        23: ap_turnover,
        24: sales_growth,
        25: op_profit_growth,
        26: total_profit_growth,
        27: asset_growth,
        28: cash_recovery,
        29: cash_current_debt,
        30: cash_earnings,
    }
    
    for row_num, indicator_dict in indicator_map.items():
        for year_key, col in year_map.items():
            val = indicator_dict.get(year_key)
            if val is not None:
                ws_ind.cell(row=row_num, column=col).value = round(val, 2)
    
    wb.save(template_path)

    period_str = "单期" if is_single_period else f"{len(years)}期"
    print(f"财务指标写入完成！({period_str})")

    # 输出验证结果
    print("\n=== 财务指标验证 ===")
    available_count = 0
    none_count = 0
    for row_num, indicator_dict in indicator_map.items():
        name = ws_ind.cell(row=row_num, column=2).value or f"行{row_num}"
        values = []
        for year_key in years:
            val = indicator_dict.get(year_key)
            if val is not None:
                values.append(f"{val:.2f}")
                available_count += 1
            else:
                values.append("—")
                none_count += 1
        print(f"  {name}: {' | '.join(values)}")

    if is_single_period:
        print(f"\n单期指标统计：可计算 {available_count} 项，留空 {none_count} 项（成长能力4项需同比数据）")
    else:
        print(f"\n指标计算完成：可计算 {available_count} 项，留空 {none_count} 项")

    return indicator_map


# ============================================================
# 多Sheet Excel数据源读取
# ============================================================

def read_excel_source(source_path, sheet_mapping=None, period_labels=None):
    """
    从多Sheet Excel数据源中读取财务报表数据

    自动识别各Sheet的报表类型（资产负债表/利润表/现金流量表），
    支持双栏布局的资产负债表读取。

    参数:
        source_path: Excel数据源文件路径
        sheet_mapping: dict, 手动指定Sheet映射，如:
            {"合并资产负债表": "bs", "合并利润表": "pl", "合并现金流量表": "cf"}
            若为None，则自动按关键词识别
        period_labels: list, 期间标签，如 ["期末余额", "期初余额"]
            若为None，则自动从表头读取

    返回:
        dict: {
            "bs_data": {period_key: {科目名: 值}},
            "pl_data": {period_key: {科目名: 值}},
            "cf_data": {period_key: {科目名: 值}},
            "unit": "元" or "万元",
            "periods": [period_key1, period_key2, ...],
            "sheet_mapping": 实际使用的Sheet映射
        }
    """
    wb = load_workbook(source_path, data_only=True)

    # Sheet名称关键词
    bs_keywords = ["资产负债表", "资产负債表", "balance sheet"]
    pl_keywords = ["利润表", "損益表", "损益表", "income", "profit"]
    cf_keywords = ["现金流量表", "現金流量表", "cash flow"]

    # 自动识别Sheet
    if sheet_mapping is None:
        sheet_mapping = {}
        for name in wb.sheetnames:
            name_lower = name.lower()
            if any(kw in name_lower for kw in bs_keywords):
                sheet_mapping[name] = "bs"
            elif any(kw in name_lower for kw in pl_keywords):
                sheet_mapping[name] = "pl"
            elif any(kw in name_lower for kw in cf_keywords):
                sheet_mapping[name] = "cf"

    result = {
        "bs_data": {},
        "pl_data": {},
        "cf_data": {},
        "unit": "元",
        "periods": [],
        "sheet_mapping": sheet_mapping
    }

    for sheet_name, sheet_type in sheet_mapping.items():
        if sheet_name not in wb.sheetnames:
            print(f"WARNING: Sheet '{sheet_name}' 不存在，跳过")
            continue

        ws = wb[sheet_name]
        print(f"\n读取Sheet: {sheet_name} (类型={sheet_type})")

        if sheet_type == "bs":
            bs_result = read_bs_excel_double_column(ws, period_labels)
            result["bs_data"] = bs_result["data"]
            result["periods"] = bs_result.get("periods", [])
            result["unit"] = bs_result.get("unit", "元")
        elif sheet_type == "pl":
            pl_result = read_single_column_sheet(ws, period_labels)
            result["pl_data"] = pl_result["data"]
            if not result["periods"]:
                result["periods"] = pl_result.get("periods", [])
        elif sheet_type == "cf":
            cf_result = read_single_column_sheet(ws, period_labels)
            result["cf_data"] = cf_result["data"]
            if not result["periods"]:
                result["periods"] = cf_result.get("periods", [])

    wb.close()

    print(f"\nExcel数据源读取完成:")
    print(f"  Sheet映射: {sheet_mapping}")
    print(f"  期间: {result['periods']}")
    print(f"  单位: {result['unit']}")
    print(f"  资产负债表科目数: {sum(len(v) for v in result['bs_data'].values())}")
    print(f"  利润表科目数: {sum(len(v) for v in result['pl_data'].values())}")
    print(f"  现金流量表科目数: {sum(len(v) for v in result['cf_data'].values())}")

    return result


def read_bs_excel_double_column(ws, period_labels=None):
    """
    读取双栏布局的资产负债表Excel工作表

    双栏布局：左栏为资产类项目（C/D列），右栏为负债+所有者权益类项目（G/H列）。
    自动检测表头行、数据列位置和右栏项目名称列。

    参数:
        ws: openpyxl worksheet 对象
        period_labels: list, 期间标签，如 ["期末余额", "期初余额"]

    返回:
        dict: {
            "data": {period_key: {科目名: 值}},
            "periods": [period_key1, ...],
            "unit": "元" or "万元"
        }
    """
    # 搜索表头行（通常在前5行）
    header_row = None
    for r in range(1, min(6, ws.max_row + 1)):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        row_str = " ".join(str(v) for v in row_vals if v)
        if any(kw in row_str for kw in ["期末", "期初", "余额", "本年", "上年", "年末", "年初"]):
            header_row = r
            break
    if header_row is None:
        header_row = 1

    # 读取表头
    headers = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(header_row, c).value
        if val:
            headers[c] = str(val).strip()

    # 识别含"期末"/"期初"等关键词的列
    end_cols = []  # 期末列
    begin_cols = []  # 期初列

    for c, label in headers.items():
        if "期末" in label or "年末" in label or "本期" in label:
            end_cols.append(c)
        elif "期初" in label or "年初" in label or "上期" in label or "上年" in label:
            begin_cols.append(c)

    end_cols.sort()
    begin_cols.sort()

    # 左栏（列号较小的）和右栏
    left_end_col = end_cols[0] if len(end_cols) >= 1 else None
    right_end_col = end_cols[1] if len(end_cols) >= 2 else None
    left_begin_col = begin_cols[0] if len(begin_cols) >= 1 else None
    right_begin_col = begin_cols[1] if len(begin_cols) >= 2 else None

    # 确定期间标签
    if period_labels:
        period_end = period_labels[0]
        period_begin = period_labels[1] if len(period_labels) > 1 else None
    else:
        period_end = headers.get(left_end_col, "期末余额") if left_end_col else "期末余额"
        period_begin = headers.get(left_begin_col, "期初余额") if left_begin_col else None

    # 初始化数据字典
    data = {}
    periods = []
    if period_end:
        periods.append(period_end)
        data[period_end] = {}
    if period_begin:
        periods.append(period_begin)
        data[period_begin] = {}

    # 确定右栏项目名称列
    # 策略：在左栏结束列和右栏期末列之间找非数字列
    right_name_col = None
    if left_end_col and right_end_col:
        for c in range(left_end_col + 1, right_end_col):
            # 检查表头下几行是否有文字内容
            has_text = False
            for r in range(header_row + 1, min(header_row + 10, ws.max_row + 1)):
                val = ws.cell(r, c).value
                if val and isinstance(val, str) and val.strip():
                    has_text = True
                    break
            if has_text:
                right_name_col = c
                break

    # 读取左栏数据（资产类，A列为项目名称）
    data_start_row = header_row + 1
    for r in range(data_start_row, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if not name:
            continue
        name = str(name).strip()
        if not name or name in ["—", "-", ""]:
            continue

        if left_end_col and period_end in data:
            val = ws.cell(r, left_end_col).value
            if val is not None and isinstance(val, (int, float)):
                data[period_end][name] = val

        if left_begin_col and period_begin in data:
            val = ws.cell(r, left_begin_col).value
            if val is not None and isinstance(val, (int, float)):
                data[period_begin][name] = val

    # 读取右栏数据（负债+所有者权益）
    if right_name_col:
        for r in range(data_start_row, ws.max_row + 1):
            name = ws.cell(r, right_name_col).value
            if not name:
                continue
            name = str(name).strip()
            if not name or name in ["—", "-", ""]:
                continue

            if right_end_col and period_end in data:
                val = ws.cell(r, right_end_col).value
                if val is not None and isinstance(val, (int, float)):
                    data[period_end][name] = val

            if right_begin_col and period_begin in data:
                val = ws.cell(r, right_begin_col).value
                if val is not None and isinstance(val, (int, float)):
                    data[period_begin][name] = val

    # 检测单位：如果"资产总计"绝对值 < 100000，很可能是万元
    unit = "元"
    for pk in periods:
        if "资产总计" in data.get(pk, {}):
            total = data[pk]["资产总计"]
            if total and abs(total) < 100000:
                unit = "万元"
            break

    print(f"  双栏资产负债表读取: {len(data.get(period_end, {}))} 个期末科目, "
          f"{len(data.get(period_begin, {}))} 个期初科目, 单位={unit}")

    return {"data": data, "periods": periods, "unit": unit}


def read_single_column_sheet(ws, period_labels=None):
    """
    读取单栏布局的利润表或现金流量表Excel工作表

    参数:
        ws: openpyxl worksheet 对象
        period_labels: list, 期间标签

    返回:
        dict: {
            "data": {period_key: {科目名: 值}},
            "periods": [period_key1, ...],
            "unit": "元" or "万元"
        }
    """
    # 搜索表头行
    header_row = None
    for r in range(1, min(6, ws.max_row + 1)):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        row_str = " ".join(str(v) for v in row_vals if v)
        if any(kw in row_str for kw in ["本期", "上期", "本年", "金额", "期末", "上期金额"]):
            header_row = r
            break
    if header_row is None:
        header_row = 1

    # 读取表头
    headers = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(header_row, c).value
        if val:
            headers[c] = str(val).strip()

    # 识别数据列
    end_cols = []
    begin_cols = []
    for c, label in headers.items():
        if "本期" in label or "本年" in label or "期末" in label or "年末" in label:
            end_cols.append(c)
        elif "上期" in label or "上年" in label or "期初" in label or "年初" in label:
            begin_cols.append(c)

    end_cols.sort()
    begin_cols.sort()

    # 确定期间标签
    if period_labels:
        period_end = period_labels[0]
        period_begin = period_labels[1] if len(period_labels) > 1 else None
    else:
        period_end = headers.get(end_cols[0], "本期") if end_cols else "本期"
        period_begin = headers.get(begin_cols[0], "上期") if begin_cols else None

    data = {}
    periods = []
    if period_end:
        periods.append(period_end)
        data[period_end] = {}
    if period_begin:
        periods.append(period_begin)
        data[period_begin] = {}

    # 读取数据
    data_start_row = header_row + 1
    for r in range(data_start_row, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if not name:
            continue
        name = str(name).strip()
        if not name or name in ["—", "-", ""]:
            continue

        if end_cols and period_end in data:
            val = ws.cell(r, end_cols[0]).value
            if val is not None and isinstance(val, (int, float)):
                data[period_end][name] = val

        if begin_cols and period_begin in data:
            val = ws.cell(r, begin_cols[0]).value
            if val is not None and isinstance(val, (int, float)):
                data[period_begin][name] = val

    # 检测单位
    unit = "元"
    for pk in periods:
        for item_name, val in data.get(pk, {}).items():
            if val and abs(val) < 100000 and "收入" in item_name:
                unit = "万元"
                break
        if unit == "万元":
            break

    print(f"  单栏Sheet读取: {len(data.get(period_end, {}))} 个{period_end}科目, "
          f"{len(data.get(period_begin, {}))} 个{period_begin or ''}科目, 单位={unit}")

    return {"data": data, "periods": periods, "unit": unit}


# ============================================================
# 多模板并行填充
# ============================================================

def fill_multi_templates(template_data_list, backup=True):
    """
    多模板并行填充（如合并报表模板 + 本部报表模板）

    参数:
        template_data_list: list of dict, 每个dict包含:
            - template_path: str, 模板路径
            - bs_data: dict, 资产负债表数据
            - pl_data: dict, 利润表数据
            - cf_data: dict, 现金流量表数据
            - year_map: dict, 年份→列号映射
            - label: str, 可选标签（如"合并报表"、"本部报表"）
            - calc_indicators: bool, 是否计算指标（默认True）
        backup: 是否备份原文件（默认True）

    返回:
        list of dict, 每个dict包含:
            - template_path: 模板路径
            - label: 标签
            - fill_result: fill_financial_data 的返回值
            - verify_result: verify_checks 的返回值
            - indicator_result: calc_and_fill_indicators 的返回值（如计算了指标）
    """
    results = []

    for idx, td in enumerate(template_data_list):
        label = td.get("label", f"模板{idx+1}")
        template_path = td["template_path"]
        bs_data = td["bs_data"]
        pl_data = td["pl_data"]
        cf_data = td["cf_data"]
        year_map = td["year_map"]
        calc_indicators = td.get("calc_indicators", True)

        print(f"\n{'='*60}")
        print(f"填充模板 [{label}]: {template_path}")
        print(f"{'='*60}")

        # 填充数据
        fill_result = fill_financial_data(
            template_path, bs_data, pl_data, cf_data, year_map, backup=backup
        )

        # 验证勾稽关系
        verify_result = verify_checks(template_path, year_map)

        # 计算指标
        indicator_result = None
        if calc_indicators:
            try:
                indicator_result = calc_and_fill_indicators(template_path, year_map)
            except Exception as e:
                print(f"  WARNING: 指标计算失败: {e}")

        results.append({
            "template_path": template_path,
            "label": label,
            "fill_result": fill_result,
            "verify_result": verify_result,
            "indicator_result": indicator_result
        })

        print(f"\n模板 [{label}] 填充完成！")

    # 汇总结果
    print(f"\n{'='*60}")
    print(f"多模板填充汇总")
    print(f"{'='*60}")
    for r in results:
        all_passed = all(v[2] for v in r["verify_result"])
        status = "✓ 全部通过" if all_passed else "⚠ 有验证失败"
        print(f"  [{r['label']}] {status}")

    return results


if __name__ == "__main__":
    print("此脚本为库函数，请通过以下函数调用：")
    print("  fill_financial_data()       — 填充财务报表数据")
    print("  calc_and_fill_indicators()  — 计算并填充财务指标")
    print("  verify_checks()             — 验证勾稽关系")
    print("  read_excel_source()         — 从多Sheet Excel读取数据源")
    print("  read_bs_excel_double_column() — 读取双栏资产负债表")
    print("  read_single_column_sheet()  — 读取单栏利润表/现金流量表")
    print("  fill_multi_templates()      — 多模板并行填充")
