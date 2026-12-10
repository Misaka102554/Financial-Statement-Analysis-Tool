# -*- coding: utf-8 -*-
"""
mod_05_cashflow_statement.py
============================
模块5：经营活动现金流量分析（对应《财务报表分析与股票估值》第1版第11章，
部分口径按第2版调整）

本模块完成以下工作：

1. 从 akshare 获取最近 N 年年报的现金流量表，并按年度清洗；
2. 按 11.2 节的格式列示经营活动现金流入/流出明细；
3. 按 11.3 节计算经营活动现金流量项目与股权价值增加表项目的勾稽比率：
       营业收入现金含量 = 销售商品、提供劳务收到的现金 / 营业收入
       成本费用付现率   =（采购商品、接受劳务支付的现金/(1+增值税进项税率)
                        + 支付给职工以及为职工支付的现金）
                        /（营业成本 + 税金及附加 + 销售费用 + 管理费用）
       经营利润现金含量 = 经营活动现金流量净额 / 息前税后经营利润
       净利润现金含量   = 经营活动现金流量净额 / 净利润
4. 按 11.4 节把经营活动现金流量净额分为五种状态：
       ① < 0：入不敷出
       ② = 0：收支平衡（不可持续）
       ③ > 0 但不足以补偿当期非付现成本（折旧摊销）
       ④ > 0 且恰能补偿当期非付现成本（仅维持简单再生产）
       ⑤ > 0 且补偿当期非付现成本后仍有剩余（可扩大投资/分红）
5. 计算自由现金流（11.5 节）：
       经营资产自由现金流 = 经营活动现金流量净额 - 保全性资本支出
       保全性资本支出 ≈ 购建固定资产、无形资产和其他长期资产支付的现金
       （简化口径：未区分保全性 vs 扩张性资本支出，详见"0_分析说明"）
6. 按 11.5 节分析现金分红：
       现金分红 = 分配股利、利润或偿付利息支付的现金中的分红部分
       （简化口径：东财现金流量表不区分分红与利息，本表用该科目全口径近似）
       分红率   = 现金分红 / 净利润
7. 输出多张 Excel 成果表。

作者说明
--------
- 金额原始单位为"元"，导出 Excel 时统一换算为"亿元"；
- 所有科目中文名统一在 mod_00_language_change.py 的 cash_flow_mapping 中维护；
- 东财标准现金流量表的字段与 11.2 节格式并非一一对应，本模块对无法直接取数的
  项目（如"保全性资本支出"）采用简化口径，并在"0_分析说明"表中明确披露。
"""

from __future__ import annotations

import os
import re

import akshare as ak
import numpy as np
import pandas as pd

from mod_00_language_change import (
    cash_flow_mapping,
    column_mapping,
    report_meta_mapping,
)
from mod_01_stock_utils import get_full_stock_code

# ============================================================================
# 0. 常量与工具函数
# ============================================================================

MONEY_SCALE = 1e8          # 元 -> 亿元
MONEY_UNIT = '亿元'
EPS = 1e-9
DEFAULT_YEARS = 5
DEFAULT_VAT_RATE = 0.13      # 增值税进项税率（制造业一般纳税人），用于成本费用付现率


def _num(series) -> pd.Series:
    """转数值并填充 0；保留索引。"""
    return pd.to_numeric(series, errors='coerce').fillna(0.0)


def _zeros(index) -> pd.Series:
    return pd.Series(0.0, index=index)


def _coalesce(raw: pd.DataFrame, *keys) -> pd.Series:
    """按年度逐个字段取"第一个非零值"，用于同一科目存在多个候选字段。

    兼容 mod_00 把多个英文 key 映射到同一中文列名的情况：
    当 raw[key] 返回 DataFrame（多列同名列）时，逐列转数值并取第一个非零值。
    """
    out = None
    for key in keys:
        if key not in raw.columns:
            continue
        col = raw[key]
        # 统一为迭代形式：单列为 Series 时包装成 [Series]，多列为 DataFrame 时迭代各列
        series_list = [col] if isinstance(col, pd.Series) else [col[c] for c in col.columns]
        for s_raw in series_list:
            try:
                s = _num(s_raw)
            except TypeError:
                continue
            out = s if out is None else out.where(out.abs() > EPS, s)
    return _zeros(raw.index) if out is None else out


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


# ============================================================================
# 1. 数据获取
# ============================================================================

def _clean_annual(df: pd.DataFrame, years: int) -> pd.DataFrame:
    """把 akshare 返回的报表按"年报 + 同报告期去重 + 降序"清洗。"""
    df = df.rename(columns={**column_mapping, **cash_flow_mapping,
                           **report_meta_mapping}).copy()
    df['报告日期'] = pd.to_datetime(df['报告日期'], errors='coerce')
    df = df.dropna(subset=['报告日期'])
    df = df[df['报告日期'].dt.month == 12].copy()
    if df.empty:
        raise RuntimeError('没有可用的年报数据。')
    if '更新日期' in df.columns:
        df['更新日期'] = pd.to_datetime(df['更新日期'], errors='coerce')
        df = df.sort_values(['报告日期', '更新日期'], ascending=[False, True])
    else:
        df = df.sort_values('报告日期', ascending=False)
    df = df.drop_duplicates('报告日期', keep='last')
    df = df.sort_values('报告日期', ascending=False).head(years)
    return df.set_index('报告日期')


def fetch_cashflow(stock_code: str, years: int = DEFAULT_YEARS,
                   verbose: bool = True):
    """
    获取并清洗现金流量表数据。

    参数
    ----
    stock_code : str
        带交易所前缀的代码，如 SH600519。
    years : int
        取最近多少个年报。

    返回
    ----
    cashflow_df : DataFrame
        index 为报告日期（降序），columns 为中文科目，金额单位为元。
    stock_name : str
        股票简称。
    """
    if verbose:
        print(f'正在获取 {stock_code} 的现金流量表数据...')

    try:
        raw = ak.stock_cash_flow_sheet_by_report_em(symbol=stock_code)
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(f'获取 {stock_code} 现金流量表失败：{exc}') from exc
    if raw is None or raw.empty:
        raise RuntimeError(f'{stock_code} 未返回现金流量表数据。')

    cashflow_df = _clean_annual(raw, years)

    stock_name = stock_code
    if '股票简称' in cashflow_df.columns:
        names = cashflow_df['股票简称'].dropna().astype(str)
        if not names.empty and names.iloc[0].strip():
            stock_name = names.iloc[0].strip()

    if verbose:
        print(f'[完成] 已获取 {stock_name}（{stock_code}）{len(cashflow_df)} 个年度：'
              f'{cashflow_df.index[-1].year}~{cashflow_df.index[0].year}')

    return cashflow_df, stock_name


def fetch_operating_data(stock_code: str, years: int = DEFAULT_YEARS):
    """
    [已弃用] 获取股权价值增加表所需数据。

    独立运行 mod_05 时仍可用，但主控层应直接传入 mod_03 analyze() 的结果，
    避免重复拉取利润表+资产负债表。
    """
    import warnings
    warnings.warn(
        'fetch_operating_data 已弃用，主控层请直接传入 mod_03 analyze() 结果',
        DeprecationWarning,
        stacklevel=2,
    )
    from mod_03_equity_value_added import fetch_data as fetch_eva
    from mod_03_equity_value_added import restructure_eva_table, analyze as analyze_eva

    income_df, equity_series, _ = fetch_eva(stock_code, years=years, verbose=False)
    restructured = restructure_eva_table(income_df, equity_series)
    analyzed = analyze_eva(restructured)
    return analyzed


# ============================================================================
# 2. 现金流量表重构（11.2 节格式）
# ============================================================================

def restructure_cashflow_table(cashflow_df: pd.DataFrame) -> pd.DataFrame:
    """
    按 11.2 节的格式把标准现金流量表重构为"经营活动现金流量表"。

    返回的 DataFrame：
      - index 为报告日期（降序）；
      - columns 为按 11.2 节编号的项目，金额单位为元；
      - 投资活动 / 筹资活动项目单独列示，便于 11.5 节分析。
    """
    df = cashflow_df.copy()
    rows: dict[str, pd.Series] = {}

    # ------------------------------------------------------------------
    # 经营活动现金流入（11.2.1）
    # ------------------------------------------------------------------
    rows['(1)销售商品、提供劳务收到的现金'] = _coalesce(df, '销售商品、提供劳务收到的现金')
    rows['(2)收到的税费返还'] = _coalesce(df, '收到的税费返还')
    rows['(3)收到其他与经营活动有关的现金'] = _coalesce(df, '收到其他与经营活动有关的现金')
    # (4) 经营活动现金流入小计 = (1)+(2)+(3)
    rows['(4)经营活动现金流入小计'] = (
        rows['(1)销售商品、提供劳务收到的现金']
        + rows['(2)收到的税费返还']
        + rows['(3)收到其他与经营活动有关的现金']
    )

    # ------------------------------------------------------------------
    # 经营活动现金流出（11.2.2）
    # ------------------------------------------------------------------
    rows['(5)购买商品、接受劳务支付的现金'] = _coalesce(df, '购买商品、接受劳务支付的现金')
    rows['(6)支付给职工以及为职工支付的现金'] = _coalesce(df, '支付给职工以及为职工支付的现金')
    rows['(7)支付的各项税费'] = _coalesce(df, '支付的各项税费')
    rows['(8)支付其他与经营活动有关的现金'] = _coalesce(df, '支付其他与经营活动有关的现金')
    # (9) 经营活动现金流出小计 = (5)+(6)+(7)+(8)
    rows['(9)经营活动现金流出小计'] = (
        rows['(5)购买商品、接受劳务支付的现金']
        + rows['(6)支付给职工以及为职工支付的现金']
        + rows['(7)支付的各项税费']
        + rows['(8)支付其他与经营活动有关的现金']
    )

    # ------------------------------------------------------------------
    # (10) 经营活动产生的现金流量净额（11.2.3）
    # ------------------------------------------------------------------
    rows['(10)经营活动产生的现金流量净额'] = _coalesce(df, '经营活动产生的现金流量净额')

    # ------------------------------------------------------------------
    # 投资活动（11.5 节自由现金流用）
    # ------------------------------------------------------------------
    rows['(11)购建固定资产、无形资产和其他长期资产支付的现金'] = _coalesce(
        df, '购建固定资产、无形资产和其他长期资产支付的现金'
    )
    rows['(12)投资支付的现金'] = _coalesce(df, '投资支付的现金')
    rows['(13)投资活动产生的现金流量净额'] = _coalesce(df, '投资活动产生的现金流量净额')

    # ------------------------------------------------------------------
    # 筹资活动（11.5 节分红用）
    # ------------------------------------------------------------------
    rows['(14)分配股利、利润或偿付利息支付的现金'] = _coalesce(
        df, '分配股利、利润或偿付利息支付的现金'
    )
    rows['(15)筹资活动产生的现金流量净额'] = _coalesce(df, '筹资活动产生的现金流量净额')

    # ------------------------------------------------------------------
    # 汇总
    # ------------------------------------------------------------------
    rows['(16)现金及现金等价物净增加额'] = _coalesce(df, '现金及现金等价物净增加额')
    rows['(17)期末现金及现金等价物余额'] = _coalesce(df, '期末现金及现金等价物余额')

    result = pd.DataFrame(rows, index=df.index)
    result.index.name = '年度'
    result = result.astype(float)
    return result


# ============================================================================
# 3. 分析指标（11.3 ~ 11.5 节）
# ============================================================================

def _cashflow_state_label(op_cashflow: float, non_cash_cost: float) -> str:
    """11.4 节五种状态判断。"""
    if pd.isna(op_cashflow) or pd.isna(non_cash_cost):
        return '不适用'
    if op_cashflow < -EPS:
        return '①入不敷出（经营现金流 < 0）'
    if abs(op_cashflow) <= EPS:
        return '②收支平衡（经营现金流 ≈ 0，不可持续）'
    if op_cashflow < non_cash_cost - EPS:
        return '③不足以补偿非付现成本（折旧摊销）'
    if abs(op_cashflow - non_cash_cost) <= EPS:
        return '④恰能补偿非付现成本（仅维持简单再生产）'
    return '⑤补偿非付现成本后仍有剩余（可扩大投资/分红）'


def analyze_cashflow(
    cf_df: pd.DataFrame,
    eva_df: pd.DataFrame,
    vat_rate: float = DEFAULT_VAT_RATE,
) -> pd.DataFrame:
    """
    11.3~11.5 节的勾稽比率与状态判断。

    参数
    ----
    cf_df : DataFrame
        restructure_cashflow_table() 的结果。
    eva_df : DataFrame
        mod_03 analyze() 的结果（含营业收入、营业成本、净利润、息前税后经营利润等）。
    vat_rate : float
        增值税进项税率，用于成本费用付现率的价税分离。
    """
    # 按年度对齐（取交集，降序）
    common = cf_df.index.intersection(eva_df.index)
    cf = cf_df.loc[common].sort_index(ascending=False).copy()
    eva = eva_df.loc[common].sort_index(ascending=False).copy()

    df = cf.join(eva, how='left', rsuffix='_eva')

    # ------------------------------------------------------------------
    # 11.3.1 营业收入现金含量
    # ------------------------------------------------------------------
    df['营业收入现金含量'] = _div(
        df['(1)销售商品、提供劳务收到的现金'], df['(1)营业收入']
    )

    # ------------------------------------------------------------------
    # 11.3.2 成本费用付现率
    # ------------------------------------------------------------------
    # 分母 = 营业成本 + 税金及附加 + 销售费用 + 管理费用
    cost_denominator = (
        df['(2)营业成本'] + df['(6)税金及附加']
        + df['(8)销售费用'] + df['(10)管理费用']
    )
    # 分子 = 采购商品支付的现金/(1+增值税进项税率) + 支付给职工的现金
    buy_cash_ex_vat = df['(5)购买商品、接受劳务支付的现金'] / (1 + vat_rate)
    df['成本费用付现率'] = _div(
        buy_cash_ex_vat + df['(6)支付给职工以及为职工支付的现金'],
        cost_denominator,
    )

    # ------------------------------------------------------------------
    # 11.3.3 经营利润现金含量 / 净利润现金含量
    # ------------------------------------------------------------------
    df['经营利润现金含量'] = _div(
        df['(10)经营活动产生的现金流量净额'], df['(24)息前税后经营利润']
    )
    df['净利润现金含量'] = _div(
        df['(10)经营活动产生的现金流量净额'], df['(48)净利润']
    )

    # ------------------------------------------------------------------
    # 非付现成本（折旧摊销等）—— 11.4 节状态判断用
    # 简化口径：用 mod_02 资产资本表的"固定资产折旧"近似；
    # 若无法获取，则用经营活动现金流量净额的 30% 作为经验估计（仅用于状态判断）。
    # ------------------------------------------------------------------
    # 这里用"经营活动现金流量净额 / 经营利润现金含量"反推非付现成本：
    # 经营利润现金含量 = 经营现金流 / 经营利润
    # 非付现成本 ≈ 经营现金流 - 经营利润（仅当经营利润 > 0 时）
    # 更稳妥的做法：直接用"固定资产折旧 + 无形资产摊销"（mod_02 提供）。
    # 为保持模块独立性，这里用一个简化估计：非付现成本 ≈ 经营现金流 - 经营利润
    # 当经营利润为负时，该估计会失真，此时用经营现金流的 20% 兜底。
    estimated_non_cash = df['(10)经营活动产生的现金流量净额'] - df['(24)息前税后经营利润']
    estimated_non_cash = estimated_non_cash.where(
        estimated_non_cash > 0,
        df['(10)经营活动产生的现金流量净额'] * 0.2,
    )
    df['非付现成本(折旧摊销等,估算)'] = estimated_non_cash.clip(lower=0)

    # ------------------------------------------------------------------
    # 11.4 五种状态
    # ------------------------------------------------------------------
    df['经营现金流状态'] = [
        _cashflow_state_label(
            df['(10)经营活动产生的现金流量净额'].iloc[i],
            df['非付现成本(折旧摊销等,估算)'].iloc[i],
        )
        for i in range(len(df))
    ]

    # ------------------------------------------------------------------
    # 11.5 自由现金流与现金分红
    # ------------------------------------------------------------------
    # 经营资产自由现金流 = 经营活动现金流量净额 - 购建固定资产等支付的现金
    # （简化口径：未区分保全性 vs 扩张性资本支出）
    df['经营资产自由现金流'] = (
        df['(10)经营活动产生的现金流量净额']
        - df['(11)购建固定资产、无形资产和其他长期资产支付的现金']
    )
    df['自由现金流率'] = _div(df['经营资产自由现金流'], df['(1)营业收入'])

    # 现金分红（简化口径：用"分配股利、利润或偿付利息支付的现金"近似）
    df['现金分红(含利息,近似)'] = df['(14)分配股利、利润或偿付利息支付的现金']
    df['分红率(近似)'] = _div(df['现金分红(含利息,近似)'], df['(48)净利润'])

    # ------------------------------------------------------------------
    # 趋势变化（pp）
    # ------------------------------------------------------------------
    df['营业收入现金含量变化'] = df['营业收入现金含量'].diff(-1)
    df['净利润现金含量变化'] = df['净利润现金含量'].diff(-1)

    return df


# ============================================================================
# 4. 结论与风险提示
# ============================================================================

def _risk_flags(row) -> list[str]:
    flags: list[str] = []

    state = row.get('经营现金流状态', '')
    if state.startswith('①'):
        flags.append('经营活动现金流量净额为负，入不敷出，需关注现金链')
    elif state.startswith('②') or state.startswith('③'):
        flags.append(f'经营现金流状态：{state}，长期不可持续')

    revenue_cash = row.get('营业收入现金含量', np.nan)
    if pd.notna(revenue_cash) and revenue_cash < 0.9:
        flags.append(f'营业收入现金含量 {revenue_cash:.2f}，低于 90%，收入含金量不足')

    profit_cash = row.get('净利润现金含量', np.nan)
    if pd.notna(profit_cash) and profit_cash < 1.0:
        flags.append(f'净利润现金含量 {profit_cash:.2f}，低于 1，利润含金量不足')

    fcf = row.get('经营资产自由现金流', np.nan)
    if pd.notna(fcf) and fcf < -EPS:
        flags.append(f'经营资产自由现金流 {_money(fcf)} 为负，扩张性资本支出过大')

    payout = row.get('分红率(近似)', np.nan)
    if pd.notna(payout) and payout > 1.0:
        flags.append(f'分红率(近似) {payout:.2f}，超过 100%，可能在用存量现金分红或含大额利息')

    return flags


def build_conclusion(analyzed: pd.DataFrame) -> pd.DataFrame:
    """生成分年度结论表。"""
    records = []
    for year, row in analyzed.iterrows():
        year_text = year.strftime('%Y-%m-%d') if hasattr(year, 'strftime') else str(year)
        records.append({
            '年度': year_text,
            '经营活动现金流': (
                f"经营活动现金流入小计 {_money(row['(4)经营活动现金流入小计'])}；"
                f"经营活动现金流出小计 {_money(row['(9)经营活动现金流出小计'])}；"
                f"净额 {_money(row['(10)经营活动产生的现金流量净额'])}"
            ),
            '现金流勾稽(11.3)': (
                f"营业收入现金含量 {_num_text(row['营业收入现金含量'])}；"
                f"成本费用付现率 {_num_text(row['成本费用付现率'])}；"
                f"经营利润现金含量 {_num_text(row['经营利润现金含量'])}；"
                f"净利润现金含量 {_num_text(row['净利润现金含量'])}"
            ),
            '现金流状态(11.4)': row['经营现金流状态'],
            '自由现金流与分红(11.5)': (
                f"经营资产自由现金流 {_money(row['经营资产自由现金流'])}；"
                f"自由现金流率 {_pct(row['自由现金流率'])}；"
                f"现金分红(含利息,近似) {_money(row['现金分红(含利息,近似)'])}；"
                f"分红率(近似) {_pct(row['分红率(近似)'])}"
            ),
            '风险提示': '；'.join(_risk_flags(row)) or '未发现明显风险信号',
        })
    return pd.DataFrame(records)


# ============================================================================
# 5. Excel 输出
# ============================================================================

CASHFLOW_LINE_ORDER = [
    # 经营活动现金流入
    '(1)销售商品、提供劳务收到的现金',
    '(2)收到的税费返还',
    '(3)收到其他与经营活动有关的现金',
    '(4)经营活动现金流入小计',
    # 经营活动现金流出
    '(5)购买商品、接受劳务支付的现金',
    '(6)支付给职工以及为职工支付的现金',
    '(7)支付的各项税费',
    '(8)支付其他与经营活动有关的现金',
    '(9)经营活动现金流出小计',
    # 净额
    '(10)经营活动产生的现金流量净额',
    # 投资活动
    '(11)购建固定资产、无形资产和其他长期资产支付的现金',
    '(12)投资支付的现金',
    '(13)投资活动产生的现金流量净额',
    # 筹资活动
    '(14)分配股利、利润或偿付利息支付的现金',
    '(15)筹资活动产生的现金流量净额',
    # 汇总
    '(16)现金及现金等价物净增加额',
    '(17)期末现金及现金等价物余额',
]

_LINE_CATEGORY = {
    '(1)销售商品、提供劳务收到的现金': '经营活动流入',
    '(2)收到的税费返还': '经营活动流入',
    '(3)收到其他与经营活动有关的现金': '经营活动流入',
    '(4)经营活动现金流入小计': '经营活动流入',
    '(5)购买商品、接受劳务支付的现金': '经营活动流出',
    '(6)支付给职工以及为职工支付的现金': '经营活动流出',
    '(7)支付的各项税费': '经营活动流出',
    '(8)支付其他与经营活动有关的现金': '经营活动流出',
    '(9)经营活动现金流出小计': '经营活动流出',
    '(10)经营活动产生的现金流量净额': '经营活动净额',
    '(11)购建固定资产、无形资产和其他长期资产支付的现金': '投资活动',
    '(12)投资支付的现金': '投资活动',
    '(13)投资活动产生的现金流量净额': '投资活动',
    '(14)分配股利、利润或偿付利息支付的现金': '筹资活动',
    '(15)筹资活动产生的现金流量净额': '筹资活动',
    '(16)现金及现金等价物净增加额': '汇总',
    '(17)期末现金及现金等价物余额': '汇总',
}


def _line_category(name: str) -> str:
    return _LINE_CATEGORY.get(name, '')


def _is_ratio_column(name) -> bool:
    ratio_keywords = ('率', '占比', '占', '现金含量', '付现率', '变化', '分红率')
    return any(k in str(name) for k in ratio_keywords)


def _scale_table(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for col in out.columns:
        if pd.api.types.is_numeric_dtype(out[col]) and not _is_ratio_column(col):
            out[col] = out[col] / MONEY_SCALE
    return out


def _scale_cashflow_table(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    ratio_rows = set()  # 现金流量表本身无比例行
    for col in out.columns:
        if col == '类别' or not pd.api.types.is_numeric_dtype(out[col]):
            continue
        mask = ~out.index.isin(ratio_rows)
        out.loc[mask, col] = out.loc[mask, col] / MONEY_SCALE
    return out


def _build_info_sheet(stock_name: str, stock_code: str,
                     analyzed: pd.DataFrame, vat_rate: float) -> pd.DataFrame:
    years = analyzed.index
    year_text = f'{years[-1].year}~{years[0].year}' if len(years) else ''
    rows = [
        ('分析对象', f'{stock_name}（{stock_code}）'),
        ('分析年度', year_text),
        ('数据来源', 'akshare.stock_cash_flow_sheet_by_report_em（东方财富现金流量表年报数据）'),
        ('金额单位', '亿元（原始数据为元，导出时除以 1e8）'),
        ('11.3.1 营业收入现金含量', '销售商品、提供劳务收到的现金 / 营业收入；平稳经营阶段剔除增值税后应 ≈ 1'),
        ('11.3.2 成本费用付现率', f'[采购商品支付的现金/(1+增值税进项税率{vat_rate:.0%}) + 支付给职工的现金] /（营业成本+税金及附加+销售费用+管理费用）'),
        ('11.3.3 经营利润现金含量', '经营活动产生的现金流量净额 / 息前税后经营利润；成熟公司应 > 1'),
        ('11.3.3 净利润现金含量', '经营活动产生的现金流量净额 / 净利润；成熟公司应 > 1'),
        ('11.4 五种状态', '①经营现金流<0；②≈0；③>0但<非付现成本；④≈非付现成本；⑤>非付现成本（可扩大投资/分红）'),
        ('非付现成本估算', '简化口径：经营活动现金流量净额 - 息前税后经营利润；若为负则用经营现金流的 20% 兜底'),
        ('11.5 经营资产自由现金流', '经营活动现金流量净额 - 购建固定资产、无形资产和其他长期资产支付的现金（未区分保全性 vs 扩张性）'),
        ('11.5 现金分红(近似)', '"分配股利、利润或偿付利息支付的现金"全口径近似（东财不区分分红与利息）'),
        ('重要提示1', '本模块不重复拉取利润表，经营利润/净利润等数据复用 mod_03 的重构结果'),
        ('重要提示2', '金融类公司的现金流量表口径与一般工商企业差异较大，本模块相关指标仅供参考'),
        ('重要提示3', '现金流量表年报数据受季节性影响较小，季报/半年报的经营现金流净额容易为负，本模块仅取年报'),
    ]
    return pd.DataFrame(rows, columns=['项目', '说明'])


def _style_sheet(ws, df: pd.DataFrame, has_index: bool = True):
    try:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return

    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    n_cols = len(df.columns) + (1 if has_index else 0)
    n_rows = len(df)

    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
        if hasattr(cell.value, 'strftime'):
            cell.number_format = 'yyyy-mm-dd'

    for r in range(2, n_rows + 2):
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            if has_index and c == 1:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='left', vertical='center')
                if hasattr(cell.value, 'strftime'):
                    cell.number_format = 'yyyy-mm-dd'
            else:
                col_name = df.columns[c - 2] if has_index else df.columns[c - 1]
                if pd.api.types.is_numeric_dtype(df[col_name]):
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    if _is_ratio_column(col_name):
                        cell.number_format = '0.00'
                    else:
                        cell.number_format = '#,##0.00;[Red]-#,##0.00'
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

    ws.column_dimensions['A'].width = 32 if has_index else 18
    for c in range(2 if has_index else 1, n_cols + 1):
        col_name = df.columns[c - 2] if has_index else df.columns[c - 1]
        width = 16
        if any(k in str(col_name) for k in ('状态', '类型', '判断', '提示')):
            width = 30
        ws.column_dimensions[get_column_letter(c)].width = width

    if has_index:
        ws.freeze_panes = 'B2'
    else:
        ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 32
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
        widths = [14, 36, 36, 30, 40, 40]
    for idx, width in enumerate(widths[:len(df.columns)], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.sheet_view.showGridLines = False


def export_results(
    analyzed: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    vat_rate: float = DEFAULT_VAT_RATE,
    output_dir: str | None = None,
    verbose: bool = True,
) -> str:
    """输出现金流量分析 Excel。"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = output_dir or os.path.join(base_dir, 'Analysis_res_05_现金流分析')
    os.makedirs(output_dir, exist_ok=True)

    safe_name = re.sub(r'[\\/:*?"<>|]', '_', str(stock_name))
    output_file = os.path.join(output_dir, f'{safe_name}_{stock_code}_现金流分析.xlsx')

    t0 = _build_info_sheet(stock_name, stock_code, analyzed, vat_rate)

    # 表1：经营活动现金流量表（行=项目，列=年度）
    line_order = [x for x in CASHFLOW_LINE_ORDER if x in analyzed.columns]
    t1 = analyzed[line_order].T
    t1.insert(0, '类别', [_line_category(x) for x in line_order])
    t1.index.name = '项目'

    # 表2：现金流勾稽比率（11.3 节）
    t2 = pd.DataFrame(
        {
            '营业收入': analyzed['(1)营业收入'],
            '销售商品、提供劳务收到的现金': analyzed['(1)销售商品、提供劳务收到的现金'],
            '营业收入现金含量': analyzed['营业收入现金含量'],
            '营业成本': analyzed['(2)营业成本'],
            '成本费用付现率': analyzed['成本费用付现率'],
            '息前税后经营利润': analyzed['(24)息前税后经营利润'],
            '经营利润现金含量': analyzed['经营利润现金含量'],
            '净利润': analyzed['(48)净利润'],
            '净利润现金含量': analyzed['净利润现金含量'],
            '经营活动产生的现金流量净额': analyzed['(10)经营活动产生的现金流量净额'],
        }
    )
    t2.index.name = '年度'

    # 表3：现金流状态与自由现金流（11.4~11.5 节）
    t3 = pd.DataFrame(
        {
            '经营活动产生的现金流量净额': analyzed['(10)经营活动产生的现金流量净额'],
            '非付现成本(折旧摊销等,估算)': analyzed['非付现成本(折旧摊销等,估算)'],
            '经营现金流状态': analyzed['经营现金流状态'],
            '购建固定资产等支付的现金': analyzed['(11)购建固定资产、无形资产和其他长期资产支付的现金'],
            '经营资产自由现金流': analyzed['经营资产自由现金流'],
            '自由现金流率': analyzed['自由现金流率'],
            '现金分红(含利息,近似)': analyzed['现金分红(含利息,近似)'],
            '分红率(近似)': analyzed['分红率(近似)'],
        }
    )
    t3.index.name = '年度'

    # 表4：结论
    t4 = build_conclusion(analyzed).set_index('年度') if len(analyzed) else pd.DataFrame()

    # 金额统一换算为亿元
    t1 = _scale_cashflow_table(t1)
    t2 = _scale_table(t2)
    t3 = _scale_table(t3)

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        t0.to_excel(writer, sheet_name='0_分析说明', index=False)
        t1.to_excel(writer, sheet_name='1_经营活动现金流量表')
        t2.to_excel(writer, sheet_name='2_现金流勾稽比率')
        t3.to_excel(writer, sheet_name='3_现金流状态与自由现金流')
        t4.to_excel(writer, sheet_name='4_结论')

        _style_text_sheet(writer.sheets['0_分析说明'], t0)
        _style_sheet(writer.sheets['1_经营活动现金流量表'], t1, has_index=True)
        _style_sheet(writer.sheets['2_现金流勾稽比率'], t2, has_index=True)
        _style_sheet(writer.sheets['3_现金流状态与自由现金流'], t3, has_index=True)
        _style_text_sheet(writer.sheets['4_结论'], t4.reset_index())

    if verbose:
        print(f'[完成] 分析完成！结果已保存至:\n{output_file}')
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

    print('\n========== 核心结论 ==========')
    print(f'股票名称: {stock_name}（{stock_code}）')
    print(f'最新年度: {year_text}；分析区间: {analyzed.index[-1].year}~{year.year}')

    print('\n【经营活动现金流量】')
    print(f"  经营活动现金流入小计: {_money(latest['(4)经营活动现金流入小计'])}")
    print(f"  经营活动现金流出小计: {_money(latest['(9)经营活动现金流出小计'])}")
    print(f"  经营活动产生的现金流量净额: {_money(latest['(10)经营活动产生的现金流量净额'])}")

    print('\n【现金流勾稽比率（11.3 节）】')
    print(f"  营业收入现金含量: {_num_text(latest['营业收入现金含量'])}")
    print(f"  成本费用付现率: {_num_text(latest['成本费用付现率'])}")
    print(f"  经营利润现金含量: {_num_text(latest['经营利润现金含量'])}")
    print(f"  净利润现金含量: {_num_text(latest['净利润现金含量'])}")

    print('\n【现金流状态（11.4 节）】')
    print(f"  {latest['经营现金流状态']}")

    print('\n【自由现金流与分红（11.5 节）】')
    print(f"  经营资产自由现金流: {_money(latest['经营资产自由现金流'])}"
          f"（自由现金流率 {_pct(latest['自由现金流率'])}）")
    print(f"  现金分红(含利息,近似): {_money(latest['现金分红(含利息,近似)'])}"
          f"（分红率近似 {_pct(latest['分红率(近似)'])}）")

    flags = _risk_flags(latest)
    print('\n【风险提示】')
    if flags:
        for flag in flags:
            print(f'  [警告] {flag}')
    else:
        print('  未发现明显风险信号')


def run_with_data(
    cashflow_df: pd.DataFrame,
    eva_analyzed: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    vat_rate: float = DEFAULT_VAT_RATE,
    verbose: bool = False,
    output_dir: str | None = None,
    export: bool = True,
):
    """
    供主控模块调用的入口：跳过 fetch，直接用已拉取的现金流量表 + mod_03 分析结果完成分析与导出。

    参数
    ----
    cashflow_df : DataFrame
        fetch_cashflow() 返回的现金流量表（index=年度Timestamp, columns=中文科目）。
    eva_analyzed : DataFrame
        mod_03 analyze() 的结果（行=年度Timestamp）。主控层直接传入，避免重复拉取利润表。
    vat_rate : float
        增值税进项税率，用于成本费用付现率计算。
    verbose : bool
        是否打印控制台结论。

    返回
    ----
    analyzed : DataFrame
        analyze_cashflow() 的结果。
    conclusion : DataFrame
        build_conclusion() 的分年度结论。
    excel_path : str
        Excel 输出路径。
    """
    cf_restructured = restructure_cashflow_table(cashflow_df)
    analyzed = analyze_cashflow(cf_restructured, eva_analyzed, vat_rate=vat_rate)
    excel_path = None
    if export:
        excel_path = export_results(
            analyzed, stock_code, stock_name, vat_rate=vat_rate, output_dir=output_dir,
            verbose=verbose,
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
        cashflow_df, stock_name = fetch_cashflow(stock_code, years=DEFAULT_YEARS)
        # 独立运行时内部拉取 mod_03 数据（会触发弃用警告）
        eva_df = fetch_operating_data(stock_code, years=DEFAULT_YEARS)

        run_with_data(
            cashflow_df, eva_df, stock_code, stock_name, verbose=True,
        )

    except Exception as exc:  # noqa: BLE001
        print(f'\n[错误] 分析过程中出现错误: {exc}')


if __name__ == '__main__':
    main()
