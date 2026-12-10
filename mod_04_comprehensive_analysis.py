# -*- coding: utf-8 -*-
"""
mod_04_comprehensive_analysis.py
================================
模块4：资产资本表与股权价值增加表综合分析
（对应《财务报表分析与股票估值》第1版第10章，部分口径按第2版调整）

本模块把 mod_02（资产资本表）和 mod_03（股权价值增加表）的结果
按第10章口径打通，完成以下工作：

1. 营运效率（10.3 节）：
       经营资产周转率       = 营业收入 / 平均经营资产
       长期经营资产周转率   = 营业收入 / 平均长期经营资产
       周转性经营投入周转率 = 营业收入 / 平均周转性经营投入
       应收账款 / 存货 / 应付账款周转率与周转天数
       营业周期 = 存货周转天数 + 应收账款周转天数
       现金周期 = 营业周期 - 应付账款周转天数

2. 投资资本回报率与杜邦分解（10.4 节）：
       ROIC（息前税后经营） = 息前税后经营利润 / 平均经营资产
       ROIC（全口径）       = 息前税后利润总额 / 平均投入资本
       税后债务成本         = 税后真实财务费用 / 平均有息债务
       ROE = ROIC ×（1 - 有息债务率）
             + (ROIC - 税后债务成本) × 财务杠杆 × 有息债务率

3. 增长与价值创造匹配（10.5 节）：
       营收增长是否伴随 ROIC / EVA 提升
       毛利-费用-周转率对 ROIC 变动的拉动分解

4. 输出多张 Excel 成果表，并给出分年度的结论与风险提示。

作者说明
--------
- 本模块**复用** mod_02 与 mod_03 的重构结果，自身不重复拉取原始报表；
- 平均余额口径：本年与上年均值，最早年度无上年数时用期末数；
- 金额单位：元（导出 Excel 时统一换算为亿元）。
"""

from __future__ import annotations

import os
import re

import numpy as np
import pandas as pd

from mod_01_stock_utils import get_full_stock_code

# 直接复用 mod_02 / mod_03 的核心函数，避免重复实现
from mod_02_asset_capital_analysis import (
    analyze as analyze_balance,
    build_conclusion as build_balance_conclusion,
    fetch_data as fetch_balance,
    fetch_income_data,
    restructure_balance_sheet,
)
from mod_03_equity_value_added import (
    DEFAULT_EXPECTED_RETURN,
    analyze as analyze_eva,
    fetch_data as fetch_eva,
    restructure_eva_table,
)

# ============================================================================
# 0. 常量与工具函数
# ============================================================================

MONEY_SCALE = 1e8          # 元 -> 亿元
MONEY_UNIT = '亿元'
EPS = 1e-9
DEFAULT_YEARS = 5


def _div(numerator, denominator):
    """安全除法：分母为 0/NaN 时返回 NaN。"""
    den = pd.to_numeric(denominator, errors='coerce')
    return numerator / den.where(den.abs() > EPS)


def _pct(x, digits: int = 2) -> str:
    if pd.isna(x):
        return '不适用'
    return f'{x:.{digits}%}'


def _money(x, digits: int = 2) -> str:
    if pd.isna(x):
        return '不适用'
    return f'{x / MONEY_SCALE:,.{digits}f} {MONEY_UNIT}'


def _num_text(x, digits: int = 2) -> str:
    if pd.isna(x):
        return '不适用'
    return f'{x:.{digits}f}'


def _avg(series: pd.Series) -> pd.Series:
    """平均余额：本年与上年均值；索引为降序，下一行即上一年。"""
    prev = series.shift(-1)
    avg = (series + prev) / 2.0
    return avg.where(avg.notna(), series)


# ============================================================================
# 1. 数据获取（复用 mod_02 / mod_03）
# ============================================================================

def fetch_all(stock_code: str, years: int = DEFAULT_YEARS, verbose: bool = True):
    """
    同时获取并重构 mod_02（资产资本表）与 mod_03（股权价值增加表）数据。

    返回
    ----
    balance_analyzed : DataFrame
        mod_02 analyze() 的结果（行=年度，列=项目）。
    eva_analyzed : DataFrame
        mod_03 analyze() 的结果（行=年度，列=项目）。
    stock_name : str
        股票简称。
    """
    # 资产资本表（mod_02 内部已取 years+1 年用于平均）
    bs_raw, stock_name = fetch_balance(stock_code, years=years, verbose=verbose)
    bs_restructured = restructure_balance_sheet(bs_raw)
    balance_analyzed = analyze_balance(bs_restructured)

    # 股权价值增加表
    income_df, equity_series, stock_name_eva = fetch_eva(
        stock_code, years=years, verbose=verbose
    )
    eva_restructured = restructure_eva_table(
        income_df, equity_series, expected_return=DEFAULT_EXPECTED_RETURN
    )
    eva_analyzed = analyze_eva(eva_restructured)

    # 对齐两个表的年度（取交集，按降序）
    common = balance_analyzed.index.intersection(eva_analyzed.index)
    balance_analyzed = balance_analyzed.loc[common].sort_index(ascending=False)
    eva_analyzed = eva_analyzed.loc[common].sort_index(ascending=False)

    if verbose:
        print(f'[完成] 综合分析已对齐 {len(common)} 个年度：'
              f'{common[-1].year}~{common[0].year}')

    return balance_analyzed, eva_analyzed, stock_name or stock_name_eva


# ============================================================================
# 2. 营运效率（10.3 节）
# ============================================================================

def compute_turnover(
    balance_df: pd.DataFrame,
    income_df: pd.DataFrame,
    base_turnover: pd.DataFrame | None = None,
) -> pd.DataFrame:
    """
    第10章口径的周转率指标。

    与 mod_02 中 compute_turnover 的差异：
      - 增加经营资产 / 长期经营资产 / 周转性经营投入周转率；
      - 复用 mod_02 资产资本表的重构结果（已经把金融资产、长期股权投资剔除）。

    参数
    ----
    balance_df : DataFrame
        资产资本表 analyze() 的结果（行=年度Timestamp）。
    income_df : DataFrame
        含"营业收入""营业成本"的利润表（行=年度Timestamp）。
    base_turnover : DataFrame | None
        mod_02 compute_turnover 的结果。传入时直接复用其中的应收/存货/应付账款
        周转率与周转天数，仅补算第10章口径的经营资产类周转率，避免重复计算。
    """
    years = list(balance_df.index)
    income = income_df.reindex(years)

    def g(name: str) -> pd.Series:
        if name in balance_df.columns:
            return pd.to_numeric(balance_df[name], errors='coerce').fillna(0.0)
        return pd.Series(0.0, index=balance_df.index)

    # 资产端余额（来自资产资本表）
    avg_op_asset = _avg(g('经营资产'))
    avg_lt_op_asset = _avg(g('长期经营资产合计'))
    avg_turnover_input = _avg(g('周转性经营投入'))

    revenue = pd.to_numeric(income['营业收入'], errors='coerce')
    cost = pd.to_numeric(income['营业成本'], errors='coerce')

    if base_turnover is not None:
        # 复用 mod_02 已算好的传统周转率，只补算第10章口径的经营资产类指标
        df = base_turnover.reindex(balance_df.index).copy()
        df['营业收入'] = revenue
        df['营业成本'] = cost
    else:
        # 经营性应收/应付/存货（来自资产资本表的明细）
        ar = g('应收账款') + g('应收票据') + g('应收票据及应收账款') + g('应收款项融资')
        inventory = g('存货')
        ap = g('应付账款') + g('应付票据') + g('应付票据及应付账款')

        avg_ar = _avg(ar)
        avg_inv = _avg(inventory)
        avg_ap = _avg(ap)

        df = pd.DataFrame(index=balance_df.index)
        df['营业收入'] = revenue
        df['营业成本'] = cost

        # ---- 传统周转率（与 mod_02 保持一致） ----
        df['平均应收账款'] = avg_ar
        df['平均存货'] = avg_inv
        df['平均应付账款'] = avg_ap
        df['应收账款周转率'] = _div(revenue, avg_ar)
        df['存货周转率'] = _div(cost, avg_inv)
        df['应付账款周转率'] = _div(cost, avg_ap)

        df['应收账款周转天数'] = _div(365.0, df['应收账款周转率'])
        df['存货周转天数'] = _div(365.0, df['存货周转率'])
        df['应付账款周转天数'] = _div(365.0, df['应付账款周转率'])
        df['营业周期(天)'] = df['存货周转天数'] + df['应收账款周转天数']
        df['现金周期(天)'] = df['营业周期(天)'] - df['应付账款周转天数']

    # ---- 第10章口径的经营资产周转率 ----
    df['平均经营资产'] = avg_op_asset
    df['平均长期经营资产'] = avg_lt_op_asset
    df['平均周转性经营投入'] = avg_turnover_input
    df['经营资产周转率'] = _div(revenue, avg_op_asset)
    df['长期经营资产周转率'] = _div(revenue, avg_lt_op_asset)
    df['周转性经营投入周转率'] = _div(revenue, avg_turnover_input.where(avg_turnover_input > 0))

    return df


# ============================================================================
# 3. ROIC / ROE 杜邦分解（10.4 节）
# ============================================================================

def _roic_label(value) -> str:
    if pd.isna(value):
        return '不适用'
    if value >= 0.15:
        return '优秀'
    if value >= 0.08:
        return '良好'
    if value >= 0.0:
        return '一般'
    return '较差（毁损价值）'


def _eva_maturity_label(row) -> str:
    """增长-价值匹配度（10.5 节核心判断）。"""
    rev_growth = row.get('营业收入同比增长率', np.nan)
    eva = row.get('(50)股权价值增加值', np.nan)
    roic = row.get('ROIC(息前税后经营)', np.nan)
    exp_ret = row.get('股东预期回报率', DEFAULT_EXPECTED_RETURN)

    if pd.isna(rev_growth) or pd.isna(eva) or pd.isna(roic):
        return '不适用'

    if eva > EPS and roic > exp_ret and rev_growth > 0.05:
        return '优质成长（高 ROIC + 正 EVA + 营收增长）'
    if eva > EPS and rev_growth <= 0.05:
        return '成熟稳健（正 EVA + 营收平稳）'
    if eva > EPS and rev_growth > 0.05 and roic <= exp_ret:
        return '增收不增利（EVA 接近 0，ROIC 未超资本成本）'
    if eva < -EPS and rev_growth > 0.05:
        return '毁灭式成长（营收增长但毁损价值）'
    if eva < -EPS:
        return '价值毁损（EVA < 0）'
    return '临界状态（EVA ≈ 0）'


def analyze_comprehensive(
    balance_df: pd.DataFrame,
    eva_df: pd.DataFrame,
    turnover_df: pd.DataFrame,
) -> pd.DataFrame:
    """
    综合分析：把资产资本表、EVA 表、周转率三张表按年度拼接，
    并计算 ROIC / ROE 杜邦分解、增长-价值匹配度。
    """
    df = pd.concat([balance_df, eva_df, turnover_df], axis=1)

    # 去重（同名列取第一个）
    df = df.loc[:, ~df.columns.duplicated()]

    # ------------------------------------------------------------------
    # 平均余额（杜邦分解用）
    # ------------------------------------------------------------------
    df['平均股东权益'] = _avg(pd.to_numeric(df['股东权益合计'], errors='coerce'))
    df['平均有息债务'] = _avg(pd.to_numeric(df['有息债务合计'], errors='coerce'))
    df['平均投入资本'] = df['平均股东权益'] + df['平均有息债务']
    df['平均经营资产'] = turnover_df['平均经营资产']
    df['平均金融资产'] = _avg(pd.to_numeric(df['金融资产合计'], errors='coerce'))
    df['平均长期股权投资'] = _avg(pd.to_numeric(df['长期股权投资'], errors='coerce'))

    # ------------------------------------------------------------------
    # ROIC（10.4 节）
    # ------------------------------------------------------------------
    # ROIC(经营) = 息前税后经营利润 / 平均经营资产
    df['ROIC(息前税后经营)'] = _div(
        df['(24)息前税后经营利润'], df['平均经营资产']
    )
    # ROIC(全口径) = 息前税后利润总额 / 平均投入资本
    df['ROIC(全口径)'] = _div(
        df['(39)息前税后利润总额'], df['平均投入资本']
    )

    # ------------------------------------------------------------------
    # 税后债务成本
    # ------------------------------------------------------------------
    df['税后债务成本'] = _div(
        df['(43)税后真实财务费用'], df['平均有息债务']
    )

    # ------------------------------------------------------------------
    # 传统 ROE / 杜邦分解（10.4 节口径）
    # ------------------------------------------------------------------
    # 传统 ROE = 净利润 / 平均股东权益
    df['ROE(杜邦)'] = _div(df['(48)净利润'], df['平均股东权益'])

    # 平均有息债务率（基于平均投入资本）
    df['平均有息债务率'] = _div(df['平均有息债务'], df['平均投入资本'])

    # 平均财务杠杆（投入资本 / 股东权益）
    df['平均财务杠杆'] = _div(df['平均投入资本'], df['平均股东权益'])

    # 书中 10.4 节的"资产端分解"口径：
    #   ROE = 经营 ROIC × (经营资产/股东权益)
    #       + 金融资产收益率 × (金融资产/股东权益)
    #       + 长期股权投资收益率 × (长期股权投资/股东权益)
    #       - 税后债务成本 × (有息债务/股东权益)
    # 各资产对应的收益（税后口径）：
    #   经营资产 → (24)息前税后经营利润
    #   金融资产 → (34)息前税后金融资产收益
    #   长期股权投资 → (36)长期股权投资收益（已在被投单位缴税，不再调整）
    #   有息债务 → (43)税后真实财务费用（是成本，作为减项）
    equity = df['平均股东权益']
    df['金融资产收益率'] = _div(df['(34)息前税后金融资产收益'], df['平均金融资产'])
    df['长期股权投资收益率'] = _div(df['(36)长期股权投资收益'], df['平均长期股权投资'])

    df['杜邦分解_经营贡献'] = _div(df['(24)息前税后经营利润'], equity)
    df['杜邦分解_金融贡献'] = _div(df['(34)息前税后金融资产收益'], equity)
    df['杜邦分解_投资贡献'] = _div(df['(36)长期股权投资收益'], equity)
    df['杜邦分解_债务成本抵减'] = -_div(df['(43)税后真实财务费用'], equity)
    df['杜邦分解_ROE合计'] = (
        df['杜邦分解_经营贡献']
        + df['杜邦分解_金融贡献']
        + df['杜邦分解_投资贡献']
        + df['杜邦分解_债务成本抵减']
    )

    # ------------------------------------------------------------------
    # 增长-价值匹配（10.5 节）
    # ------------------------------------------------------------------
    df['价值创造类型'] = df.apply(_eva_maturity_label, axis=1)
    df['ROIC 判断'] = df['ROIC(息前税后经营)'].apply(_roic_label)

    # ROIC 变动（pp）
    df['ROIC 变化(pp)'] = df['ROIC(息前税后经营)'].diff(-1) * 100.0
    df['EVA回报率 变化(pp)'] = df['EVA回报率'].diff(-1) * 100.0

    # 确保降序排列（最新年在前），供 print_summary / build_conclusion 统一使用
    df = df.sort_index(ascending=False)
    df.index.name = '年度'
    return df


# ============================================================================
# 4. 结论与风险提示
# ============================================================================

def _risk_flags(row) -> list[str]:
    flags: list[str] = []

    roic = row.get('ROIC(息前税后经营)', np.nan)
    exp_ret = row.get('股东预期回报率', DEFAULT_EXPECTED_RETURN)
    if pd.notna(roic) and roic < exp_ret:
        flags.append(f'ROIC {roic:.2%} 低于股东预期回报率 {exp_ret:.0%}，经营资产未创造超额收益')

    debt_effect = row.get('杜邦分解_债务成本抵减', np.nan)
    if pd.notna(debt_effect) and debt_effect < -EPS:
        flags.append(f'债务成本抵减 ROE {-debt_effect:.2%}，关注税后债务成本对利润的侵蚀')

    cash_cycle = row.get('现金周期(天)', np.nan)
    if pd.notna(cash_cycle) and cash_cycle > 120:
        flags.append(f'现金周期 {cash_cycle:.0f} 天，营运资金占用时间较长')

    op_turnover = row.get('经营资产周转率', np.nan)
    if pd.notna(op_turnover) and op_turnover < 0.5:
        flags.append(f'经营资产周转率 {op_turnover:.2f} 次/年，资产使用效率偏低')

    rev_growth = row.get('营业收入同比增长率', np.nan)
    roic_change = row.get('ROIC 变化(pp)', np.nan)
    if pd.notna(rev_growth) and rev_growth > 0.10 and pd.notna(roic_change) and roic_change < -2:
        flags.append('营收高速增长但 ROIC 下滑超 2pp，可能存在"增收不增利"')

    eva = row.get('(50)股权价值增加值', np.nan)
    if pd.notna(eva) and eva < -EPS:
        flags.append(f'股权价值增加值 {_money(eva)}，当年毁损股东价值')

    return flags


def build_conclusion(analyzed: pd.DataFrame) -> pd.DataFrame:
    """生成分年度综合结论表。"""
    records = []
    for year, row in analyzed.iterrows():
        year_text = year.strftime('%Y-%m-%d') if hasattr(year, 'strftime') else str(year)
        records.append({
            '年度': year_text,
            '营运效率': (
                f"经营资产周转率 {_num_text(row['经营资产周转率'])} 次；"
                f"长期经营资产周转率 {_num_text(row['长期经营资产周转率'])} 次；"
                f"现金周期 {_num_text(row['现金周期(天)'])} 天"
            ),
            '回报水平': (
                f"ROIC(经营) {_pct(row['ROIC(息前税后经营)'])}（{row['ROIC 判断']}）；"
                f"ROE(杜邦) {_pct(row['ROE(杜邦)'])}；"
                f"税后债务成本 {_pct(row['税后债务成本'])}"
            ),
            '杜邦分解': (
                f"经营贡献 {_pct(row['杜邦分解_经营贡献'])}；"
                f"金融贡献 {_pct(row['杜邦分解_金融贡献'])}；"
                f"投资贡献 {_pct(row['杜邦分解_投资贡献'])}；"
                f"债务成本抵减 {_pct(row['杜邦分解_债务成本抵减'])}"
            ),
            '价值判断': (
                f"{row['价值创造类型']}；"
                f"EVA {_money(row['(50)股权价值增加值'])}（{row['价值判断']}）"
            ),
            '风险提示': '；'.join(_risk_flags(row)) or '未发现明显风险信号',
        })
    return pd.DataFrame(records)


# ============================================================================
# 5. Excel 输出
# ============================================================================

COMPREHENSIVE_LINE_ORDER = [
    # 营运效率
    '营业收入', '营业成本',
    '经营资产周转率', '长期经营资产周转率', '周转性经营投入周转率',
    '应收账款周转率', '存货周转率', '应付账款周转率',
    '应收账款周转天数', '存货周转天数', '应付账款周转天数',
    '营业周期(天)', '现金周期(天)',
    # ROIC / ROE
    '平均经营资产', '平均投入资本', '平均股东权益', '平均有息债务',
    '平均金融资产', '平均长期股权投资',
    'ROIC(息前税后经营)', 'ROIC(全口径)', 'ROIC 判断',
    '金融资产收益率', '长期股权投资收益率',
    '税后债务成本',
    'ROE(杜邦)',
    '杜邦分解_经营贡献', '杜邦分解_金融贡献', '杜邦分解_投资贡献',
    '杜邦分解_债务成本抵减', '杜邦分解_ROE合计',
    '平均有息债务率', '平均财务杠杆',
    # 价值判断
    '营业收入同比增长率', '(50)股权价值增加值', 'EVA回报率',
    '价值判断', '价值创造类型',
    'ROIC 变化(pp)', 'EVA回报率 变化(pp)',
]

# 比率类关键词：判定为百分比格式（率/回报/贡献/杠杆/债务率/天数/周期/变化(pp)）。
# '周转率' 保留在元组中：经营资产/长期经营资产/周转性投入周转率数值本身是小数
#   （如 0.20），按百分比显示更直观；应收/存货/应付账款周转率在 _TURNOVER_PLAIN_METRICS 单独处理。
_RATIO_KEYWORDS = (
    '率', '占比', '占', '回报', '周转率', '天数', '周期', '变化(pp)', '贡献',
    '杠杆', '债务率',
)

# 这些指标名不含"率/回报/贡献"关键词，但本质是回报率/收益率，需按百分比显示，
# 同时避免被 _scale() 错误除以 1e8
_PERCENT_EXPLICIT_METRICS = (
    'ROIC(息前税后经营)', 'ROIC(全口径)',
    'ROE(杜邦)', '税后债务成本',
    '杜邦分解_ROE合计', '杜邦分解_债务成本抵减',
)


def _is_ratio(name) -> bool:
    """是否为比率类指标（百分比/天数/pp 等需要特殊格式，非金额）。"""
    name = str(name)
    if name in _PERCENT_EXPLICIT_METRICS:
        return True
    return any(k in name for k in _RATIO_KEYWORDS)


def _scale(df: pd.DataFrame) -> pd.DataFrame:
    """金额类指标除以 1e8 换算为亿元；比率类与周转率类不缩放。"""
    out = df.copy()
    for col in out.columns:
        if pd.api.types.is_numeric_dtype(out[col]) and not _is_ratio(col):
            out[col] = out[col] / MONEY_SCALE
    return out


def _build_info_sheet(stock_name: str, stock_code: str, analyzed: pd.DataFrame) -> pd.DataFrame:
    years = analyzed.index
    year_text = f'{years[-1].year}~{years[0].year}' if len(years) else ''
    rows = [
        ('分析对象', f'{stock_name}（{stock_code}）'),
        ('分析年度', year_text),
        ('数据来源', '复用 mod_02 资产资本表 + mod_03 股权价值增加表结果'),
        ('金额单位', '亿元（原始数据为元，导出时除以 1e8）'),
        ('经营资产周转率', '营业收入 / 平均经营资产；经营资产口径见 mod_02'),
        ('长期经营资产周转率', '营业收入 / 平均长期经营资产合计'),
        ('周转性经营投入周转率', '营业收入 / 平均周转性经营投入（仅当周转性经营投入 > 0）'),
        ('现金周期', '存货周转天数 + 应收账款周转天数 - 应付账款周转天数'),
        ('ROIC(经营)', '息前税后经营利润 / 平均经营资产'),
        ('ROIC(全口径)', '息前税后利润总额 / 平均投入资本；投入资本 = 平均股东权益 + 平均有息债务'),
        ('金融资产收益率', '息前税后金融资产收益 / 平均金融资产'),
        ('长期股权投资收益率', '长期股权投资收益 / 平均长期股权投资（长期股权投资收益已在被投单位缴税）'),
        ('税后债务成本', '税后真实财务费用 / 平均有息债务'),
        ('杜邦分解（资产端口径）', 'ROE = 经营贡献 + 金融贡献 + 投资贡献 - 债务成本抵减；各贡献 = 对应收益 / 平均股东权益'),
        ('价值创造类型', '依据营收增长、ROIC 与股东预期回报率（默认 8%）、EVA 正负综合判断'),
        ('ROIC 判断阈值', 'ROIC ≥15% 优秀；8%~15% 良好；0~8% 一般；<0 较差'),
        ('风险阈值1', '现金周期 > 120 天提示营运资金占用较长'),
        ('风险阈值2', '经营资产周转率 < 0.5 次/年提示资产使用效率偏低'),
        ('风险阈值3', '营收增长 > 10% 但 ROIC 同比下滑超 2pp 提示"增收不增利"'),
        ('重要提示1', '本模块不重新拉取报表，依赖 mod_02 与 mod_03 的重构结果；若这两模块的口径调整，本模块输出会同步变化'),
        ('重要提示2', '平均余额口径：本年与上年均值；最早年度无上年数时用期末数'),
        ('重要提示3', '金融类公司的资产资本表口径失真，本模块相关指标同样不适用'),
    ]
    return pd.DataFrame(rows, columns=['项目', '说明'])


# 这些周转天数类指标以"天"为单位，需按普通数值输出（两位小数），不能套用百分比格式
_DAYS_PLAIN_METRICS = (
    '应收账款周转天数', '存货周转天数', '应付账款周转天数',
    '营业周期(天)', '现金周期(天)',
)

# 应收账款/存货/应付账款周转率：数值范围大（如 10~50 次/年），按普通数值显示更合适
_TURNOVER_PLAIN_METRICS = (
    '应收账款周转率', '存货周转率', '应付账款周转率',
)


def _indicator_format(name) -> str:
    """根据指标名称确定 Excel 数字格式。

    百分比类（收益率、ROIC/ROE、增长率、经营/长期/周转性投入周转率、贡献等）：
        写小数比例值，套用 0.00% 显示。
    天数类（天）、应收/存货/应付账款周转率、变化(pp)：普通两位小数。
    金额类：千分位两位小数（亿元）。
    """
    name = str(name)
    # 周转天数类指标以"天"为单位，需按普通数值输出
    if name in _DAYS_PLAIN_METRICS:
        return '0.00'
    # 应收/存货/应付账款周转率：单位"次/年"，数值范围大（几十次），按普通数值
    if name in _TURNOVER_PLAIN_METRICS:
        return '0.00'
    # 同比/环比变化(pp)：百分点，普通两位小数
    if '变化(pp)' in name:
        return '0.00'
    # 显式列出的回报率/收益率指标
    if name in _PERCENT_EXPLICIT_METRICS:
        return '0.00%'
    # 其余比率类指标（经营/长期经营/周转性经营投入周转率、金融/长期股权投资收益率、
    #   增长率、杜邦分解各贡献、杠杆、债务率等）统一按百分比保留两位小数显示
    if _is_ratio(name):
        return '0.00%'
    return '#,##0.00;[Red]-#,##0.00'


def _style_sheet_transposed(ws, df: pd.DataFrame, year_width: int = 22):
    """
    为转置后的表格（行=指标，列=年度）设置样式。
    按每行指标名称与取值类型决定数字格式。
    """
    try:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return

    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    n_cols = len(df.columns) + 1  # 指标列 + 各年度列

    # 表头：A1 为指标标题，其余列为年度
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
        if hasattr(cell.value, 'strftime'):
            cell.number_format = 'yyyy-mm-dd'

    for r, (label, row) in enumerate(df.iterrows(), start=2):
        # 第一列：指标名称
        cell = ws.cell(row=r, column=1)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        cell.border = border

        # 判断该行是否为纯数值行（年度值全为数字或空）
        numeric_row = all(
            (v is None) or isinstance(v, (int, float, np.integer, np.floating))
            for v in row.tolist()
        )
        if numeric_row:
            fmt = _indicator_format(label)
            for c in range(2, n_cols + 1):
                cell = ws.cell(row=r, column=c)
                cell.alignment = Alignment(horizontal='right', vertical='center')
                cell.border = border
                cell.number_format = fmt
        else:
            for c in range(2, n_cols + 1):
                cell = ws.cell(row=r, column=c)
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                cell.border = border

    ws.column_dimensions['A'].width = 30
    for c in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = year_width
    ws.freeze_panes = 'B2'
    ws.row_dimensions[1].height = 30
    ws.sheet_view.showGridLines = False


def _style_text_sheet(ws, df: pd.DataFrame):
    try:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return

    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c in range(1, len(df.columns) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border

    for r in range(2, len(df) + 2):
        for c in range(1, len(df.columns) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

    if len(df.columns) == 2:
        widths = [24, 110]
    else:
        widths = [14, 30, 36, 40, 40, 40, 40]
    for idx, width in enumerate(widths[:len(df.columns)], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.sheet_view.showGridLines = False


def export_results(
    analyzed: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    output_dir: str | None = None,
    verbose: bool = True,
) -> str:
    """输出综合分析 Excel。"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = output_dir or os.path.join(base_dir, 'Analysis_res_04_综合分析')
    os.makedirs(output_dir, exist_ok=True)

    safe_name = re.sub(r'[\\/:*?"<>|]', '_', str(stock_name))
    output_file = os.path.join(output_dir, f'{safe_name}_{stock_code}_综合分析.xlsx')

    t0 = _build_info_sheet(stock_name, stock_code, analyzed)

    # 表1：综合指标（转置：行=指标，列=年度）
    cols = [c for c in COMPREHENSIVE_LINE_ORDER if c in analyzed.columns]
    t1 = analyzed[cols].copy()
    t1.index.name = '年度'
    t1 = _scale(t1).T
    t1.index.name = '指标'
    t1.columns.name = None

    # 表2：杜邦分解（转置：行=指标，列=年度）
    t2 = pd.DataFrame(
        {
            'ROIC(息前税后经营)': analyzed['ROIC(息前税后经营)'],
            '金融资产收益率': analyzed['金融资产收益率'],
            '长期股权投资收益率': analyzed['长期股权投资收益率'],
            '税后债务成本': analyzed['税后债务成本'],
            '经营贡献': analyzed['杜邦分解_经营贡献'],
            '金融贡献': analyzed['杜邦分解_金融贡献'],
            '投资贡献': analyzed['杜邦分解_投资贡献'],
            '债务成本抵减': analyzed['杜邦分解_债务成本抵减'],
            '杜邦分解_ROE合计': analyzed['杜邦分解_ROE合计'],
            'ROE(杜邦)': analyzed['ROE(杜邦)'],
        }
    ).T
    t2.index.name = '指标'
    t2.columns.name = None

    # 表3：营运效率（转置：行=指标，列=年度）
    t3 = pd.DataFrame(
        {
            '经营资产周转率': analyzed['经营资产周转率'],
            '长期经营资产周转率': analyzed['长期经营资产周转率'],
            '周转性经营投入周转率': analyzed['周转性经营投入周转率'],
            '应收账款周转天数': analyzed['应收账款周转天数'],
            '存货周转天数': analyzed['存货周转天数'],
            '应付账款周转天数': analyzed['应付账款周转天数'],
            '营业周期(天)': analyzed['营业周期(天)'],
            '现金周期(天)': analyzed['现金周期(天)'],
        }
    ).T
    t3.index.name = '指标'
    t3.columns.name = None

    # 表4：结论（转置：行=分析维度，列=年度）
    t4 = build_conclusion(analyzed).set_index('年度').T if len(analyzed) else pd.DataFrame()
    t4.index.name = '分析维度'
    t4.columns.name = None

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        t0.to_excel(writer, sheet_name='0_分析说明', index=False)
        t1.to_excel(writer, sheet_name='1_综合指标')
        t2.to_excel(writer, sheet_name='2_杜邦分解')
        t3.to_excel(writer, sheet_name='3_营运效率')
        t4.to_excel(writer, sheet_name='4_结论')

        _style_text_sheet(writer.sheets['0_分析说明'], t0)
        _style_sheet_transposed(writer.sheets['1_综合指标'], t1)
        _style_sheet_transposed(writer.sheets['2_杜邦分解'], t2)
        _style_sheet_transposed(writer.sheets['3_营运效率'], t3)
        _style_sheet_transposed(writer.sheets['4_结论'], t4, year_width=42)

    if verbose:
        print(f'[完成] 综合分析完成！结果已保存至:\n{output_file}')
    return output_file


# ============================================================================
# 6. 主程序
# ============================================================================

def print_summary(analyzed: pd.DataFrame, stock_name: str, stock_code: str,
                  verbose: bool = True):
    """在控制台打印最新年度核心结论。"""
    if not verbose:
        return
    if analyzed.empty:
        return
    latest = analyzed.iloc[0]
    year = analyzed.index[0]
    year_text = year.strftime('%Y-%m-%d') if hasattr(year, 'strftime') else str(year)

    print('\n========== 综合分析核心结论 ==========')
    print(f'股票名称: {stock_name}（{stock_code}）')
    print(f'最新年度: {year_text}；分析区间: {analyzed.index[-1].year}~{year.year}')

    print('\n【营运效率】')
    print(f"  经营资产周转率: {_num_text(latest['经营资产周转率'])} 次/年；"
          f"长期经营资产周转率: {_num_text(latest['长期经营资产周转率'])} 次/年")
    print(f"  现金周期: {_num_text(latest['现金周期(天)'])} 天"
          f"（存货 {_num_text(latest['存货周转天数'])} 天 + "
          f"应收 {_num_text(latest['应收账款周转天数'])} 天 - "
          f"应付 {_num_text(latest['应付账款周转天数'])} 天）")

    print('\n【回报水平（10.4 节）】')
    print(f"  ROIC(经营): {_pct(latest['ROIC(息前税后经营)'])}（{latest['ROIC 判断']}）")
    print(f"  金融资产收益率: {_pct(latest['金融资产收益率'])}；"
          f"长期股权投资收益率: {_pct(latest['长期股权投资收益率'])}")
    print(f"  税后债务成本: {_pct(latest['税后债务成本'])}")
    print(f"  ROE(杜邦): {_pct(latest['ROE(杜邦)'])} = "
          f"经营 {_pct(latest['杜邦分解_经营贡献'])} + "
          f"金融 {_pct(latest['杜邦分解_金融贡献'])} + "
          f"投资 {_pct(latest['杜邦分解_投资贡献'])} + "
          f"债务抵减 {_pct(latest['杜邦分解_债务成本抵减'])}")

    print('\n【价值判断（10.5 节）】')
    print(f"  价值创造类型: {latest['价值创造类型']}")
    print(f"  股权价值增加值: {_money(latest['(50)股权价值增加值'])}"
          f"（{latest['价值判断']}）")

    flags = _risk_flags(latest)
    print('\n【风险提示】')
    if flags:
        for flag in flags:
            print(f'  [警告] {flag}')
    else:
        print('  未发现明显风险信号')


def run_with_data(
    balance_analyzed: pd.DataFrame,
    eva_analyzed: pd.DataFrame,
    turnover_df: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    verbose: bool = False,
    output_dir: str | None = None,
    export: bool = True,
):
    """
    供主控模块调用的入口：跳过 fetch，直接用 mod_02 / mod_03 的 analyze 结果完成综合分析与导出。

    参数
    ----
    balance_analyzed : DataFrame
        mod_02 analyze() 的结果（行=年度Timestamp, 列=项目）。
    eva_analyzed : DataFrame
        mod_03 analyze() 的结果（行=年度Timestamp, 列=项目）。
    turnover_df : DataFrame
        周转率表（来自 compute_turnover）。
    verbose : bool
        是否打印控制台结论。

    返回
    ----
    analyzed : DataFrame
        analyze_comprehensive() 的结果。
    conclusion : DataFrame
        build_conclusion() 的分年度结论。
    excel_path : str
        Excel 输出路径。
    """
    analyzed = analyze_comprehensive(balance_analyzed, eva_analyzed, turnover_df)
    excel_path = None
    if export:
        excel_path = export_results(
            analyzed, stock_code, stock_name, output_dir=output_dir, verbose=verbose
        )
    conclusion = build_conclusion(analyzed)
    print_summary(analyzed, stock_name, stock_code, verbose=verbose)

    return analyzed, conclusion, excel_path


def main():
    user_input = input('请输入股票名称或代码: ').strip()
    stock_code = get_full_stock_code(user_input)
    if not stock_code:
        print('[错误] 无法识别股票代码，请检查输入是否正确。')
        return

    try:
        balance_df, eva_df, stock_name = fetch_all(stock_code, years=DEFAULT_YEARS)

        # 周转率（需要营业收入/成本）
        income_df = fetch_income_data(stock_code, years=DEFAULT_YEARS)
        turnover_df = compute_turnover(balance_df, income_df)

        run_with_data(
            balance_df, eva_df, turnover_df, stock_code, stock_name, verbose=True,
        )

    except Exception as exc:  # noqa: BLE001
        print(f'\n[错误] 综合分析过程中出现错误: {exc}')
        raise


if __name__ == '__main__':
    main()
