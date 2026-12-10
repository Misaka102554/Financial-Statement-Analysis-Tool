# -*- coding: utf-8 -*-
"""
mod_02_asset_capital_analysis.py
================================
模块2：资产资本分析（对应《财务报表分析与股票估值》第2版第8章）

本模块完成以下工作：

1. 从 akshare 获取最近 N 年年报资产负债表；
2. 按第2版第8章表8-2、表8-3的口径，把标准资产负债表重构为“资产资本表”：
       资产 = 金融资产 + 长期股权投资 + 经营资产
       经营资产 = 长期经营资产 + 周转性经营投入
       周转性经营投入 = 营运资产 - 营运负债
       资本 = 短期债务 + 长期债务 + 股东权益
3. 进行资产类别结构、资产期限结构、资本来源结构、资本期限结构分析；
4. 计算长期融资净值、短期融资净值、周转性经营投入长期化率，判断
   “匹配 / 稳健 / 激进（短融长投）”的资产资本结构；
5. 保留传统流动比率、速动比率、传统营运资本，作为与书中新指标的对比；
6. 输出多张 Excel 成果表，并给出分年度的结论与风险提示；
7. 可选：结合利润表计算应收账款、存货、应付账款周转天数（第10章辅助指标）。

作者说明
--------
- 金额原始单位为“元”，导出 Excel 时统一换算为“亿元”，便于阅读；
- 所有分类口径集中在 mod_00_language_change.py，便于维护；
- 对金融类公司或含金融子公司的公司，资产资本表口径可能失真，模块会给出提示。
"""

from __future__ import annotations

import os
import re

import akshare as ak
import numpy as np
import pandas as pd

from mod_00_language_change import (
    asset_classification,
    balance_sheet_aliases,
    balance_sheet_mapping,
    balance_sheet_simple_accounts,
    capital_classification,
    column_mapping,
    equity_deductions,
    long_term_operating_asset_deductions,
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

# 长期融资净值/短期融资净值的“匹配”容忍度：资本总额的 1%
MATCH_TOLERANCE = 0.01


def _num(series) -> pd.Series:
    """转数值并填充 0；保留索引。"""
    return pd.to_numeric(series, errors='coerce').fillna(0.0)


def _zeros(index) -> pd.Series:
    return pd.Series(0.0, index=index)


def _coalesce(raw: pd.DataFrame, *keys) -> pd.Series:
    """
    按年度逐个字段取“第一个非零值”。

    适用于同一科目存在多个候选字段的情况，例如：
      - 其他应收款：优先“其他应收款合计”，缺失年份再用“其他应收款”；
      - 交易性金融资产：优先“交易性金融资产”/“以公允价值计量且其变动
        计入当期损益的金融资产”。

    兼容 mod_00 把多个英文 key 映射到同一中文列名的情况：
    当 raw[key] 返回 DataFrame 时，对每列按"第一个非零值"合并。
    """
    out = None
    for key in keys:
        if key not in raw.columns:
            continue
        col = raw[key]
        series_list = [col] if isinstance(col, pd.Series) else [col[c] for c in col.columns]
        for s_raw in series_list:
            try:
                s = _num(s_raw)
            except TypeError:
                continue
            out = s if out is None else out.where(out.abs() > EPS, s)
    return _zeros(raw.index) if out is None else out


def _sum(raw: pd.DataFrame, *keys) -> pd.Series:
    """多个字段相加（用于确实需要加总的明细科目）。"""
    out = _zeros(raw.index)
    for key in keys:
        if key in raw.columns:
            out = out + _num(raw[key])
    return out


def _prefer_or_sum(raw: pd.DataFrame, prefer_keys, fallback_keys) -> pd.Series:
    """优先取总额字段；总额缺失的年度再用明细字段加总。"""
    total = _coalesce(raw, *prefer_keys)
    detail = _sum(raw, *fallback_keys)
    return total.where(total.abs() > EPS, detail)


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
# 1. 数据获取与科目归并
# ============================================================================

def _build_accounts(raw: pd.DataFrame) -> pd.DataFrame:
    """
    把已经重命名为中文的资产负债表科目归并为资产资本表科目。

    参数 raw 的列名应为 mod_00 中 balance_sheet_mapping 映射后的中文名，
    因此本函数不再出现 akshare 的英文字段名。

    这一步解决三个问题：
      1. 新旧准则字段名不同；
      2. 同一科目存在“总额字段 + 明细字段”，直接相加会重复计算；
      3. 转置后出现重复中文列名，导致 reindex 报错。
    """
    raw = raw.copy()

    # 1:1 对应的科目：清单集中维护在 mod_00 中
    accounts = {
        name: _coalesce(raw, name)
        for name in balance_sheet_simple_accounts
    }

    # ---- 预计负债：新数据源用“预计负债”，旧数据源用“预计负债（旧）” ----
    accounts['预计负债'] = _coalesce(raw, '预计负债', '预计负债（旧）')

    # ---- 交易性金融资产 / 负债：优先总额，缺失时用明细加总 ----
    accounts['交易性金融资产'] = _prefer_or_sum(
        raw,
        ['交易性金融资产', '以公允价值计量且其变动计入当期损益的金融资产'],
        ['交易性金融资产—指定为FVTPL',
         '指定为以公允价值计量且其变动计入当期损益的金融资产'],
    )
    accounts['交易性金融负债'] = _prefer_or_sum(
        raw,
        ['交易性金融负债', '以公允价值计量且其变动计入当期损益的金融负债'],
        ['交易性金融负债—指定为FVTPL',
         '指定为以公允价值计量且其变动计入当期损益的金融负债'],
    )

    # ---- 应收/应付票据及账款：分开列示优先；只有合并列示时才用合并数 ----
    note_r = _coalesce(raw, '应收票据')
    acct_r = _coalesce(raw, '应收账款')
    combined_r = _coalesce(raw, '应收票据及应收账款')
    has_separate_r = (note_r.abs() + acct_r.abs()) > EPS
    accounts['应收票据'] = note_r.where(has_separate_r, 0.0)
    accounts['应收账款'] = acct_r.where(has_separate_r, 0.0)
    accounts['应收票据及应收账款'] = combined_r.where(~has_separate_r, 0.0)

    note_p = _coalesce(raw, '应付票据')
    acct_p = _coalesce(raw, '应付账款')
    combined_p = _coalesce(raw, '应付票据及应付账款')
    has_separate_p = (note_p.abs() + acct_p.abs()) > EPS
    accounts['应付票据'] = note_p.where(has_separate_p, 0.0)
    accounts['应付账款'] = acct_p.where(has_separate_p, 0.0)
    accounts['应付票据及应付账款'] = combined_p.where(~has_separate_p, 0.0)

    # ---- 其他应收/应付款：优先“合计”，缺失时用明细 ----
    accounts['其他应收款'] = _prefer_or_sum(
        raw, ['其他应收款合计'], ['其他应收款']
    )
    # 新准则的“其他应付款”通常包含应付利息、应付股利。
    # 书中把应付利息归入短期债务、把应付股利归入股东权益，因此这里先剔除，
    # 避免同一笔款项在营运负债和资本端重复计算。
    other_pay = _prefer_or_sum(
        raw, ['其他应付款合计'], ['其他应付款']
    )
    accounts['其他应付款'] = (
        other_pay - accounts['应付利息'] - accounts['应付股利']
    ).clip(lower=0)

    # ---- 持有待售资产/负债：新旧准则字段 ----
    accounts['持有待售资产'] = _coalesce(
        raw, '持有待售资产', '划分为持有待售的资产'
    )
    accounts['持有待售负债'] = _coalesce(
        raw, '持有待售负债', '划分为持有待售的负债'
    )

    # ---- 存货：书中表8-2注明“存货（含消耗性生物资产）” ----
    accounts['存货'] = _sum(raw, '存货', '消耗性生物资产')

    # ---- 其他权益工具：优先总额；否则优先股 + 永续债 ----
    accounts['其他权益工具'] = _prefer_or_sum(
        raw, ['其他权益工具'], ['优先股', '永续债']
    )

    # ---- 保证合计项至少有一个来源 ----
    accounts['资产总计'] = accounts['资产总计'].where(
        accounts['资产总计'].abs() > EPS, accounts['负债和所有者权益总计']
    )
    accounts['负债和所有者权益总计'] = accounts['负债和所有者权益总计'].where(
        accounts['负债和所有者权益总计'].abs() > EPS, accounts['资产总计']
    )
    accounts['所有者权益合计'] = accounts['所有者权益合计'].where(
        accounts['所有者权益合计'].abs() > EPS,
        accounts['归属于母公司所有者权益合计'] + accounts['少数股东权益'],
    )

    return pd.DataFrame(accounts, index=raw.index)


def fetch_data(stock_code: str, years: int = DEFAULT_YEARS, verbose: bool = True,
               raw_df=None):
    """
    获取并清洗资产负债表数据。

    参数
    ----
    stock_code : str
        带交易所前缀的代码，如 SH600519。
    years : int
        取最近多少个年报。
    verbose : bool
        是否打印进度。

    返回
    ----
    df : DataFrame
        index 为中文科目，columns 为报告年度（Timestamp），金额单位为元。
    stock_name : str
        股票简称。
    """
    if verbose:
        print(f'正在获取 {stock_code} 的资产负债表数据...')

    try:
        if raw_df is None:
            raw_df = ak.stock_balance_sheet_by_report_em(symbol=stock_code)
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(f'获取 {stock_code} 资产负债表失败：{exc}') from exc

    if raw_df is None or raw_df.empty:
        raise RuntimeError(f'{stock_code} 未返回资产负债表数据，请检查代码是否正确。')

    # 先把 akshare 的英文字段统一重命名为中文，后续代码只使用中文键
    df = raw_df.rename(
        columns={**balance_sheet_mapping, **report_meta_mapping}
    ).copy()

    df['报告日期'] = pd.to_datetime(df['报告日期'], errors='coerce')
    df = df.dropna(subset=['报告日期'])

    # 只保留年报（12月31日）
    df = df[df['报告日期'].dt.month == 12].copy()
    if df.empty:
        raise RuntimeError(f'{stock_code} 没有可用的年报数据。')

    # 同一报告期可能有多条记录，保留最新更新的一条
    if '更新日期' in df.columns:
        df['更新日期'] = pd.to_datetime(df['更新日期'], errors='coerce')
        df = df.sort_values(['报告日期', '更新日期'], ascending=[False, True])
    else:
        df = df.sort_values('报告日期', ascending=False)
    df = df.drop_duplicates('报告日期', keep='last')
    df = df.sort_values('报告日期', ascending=False).head(years)

    stock_name = stock_code
    if '股票简称' in df.columns:
        names = df['股票简称'].dropna().astype(str)
        if not names.empty and names.iloc[0].strip():
            stock_name = names.iloc[0].strip()

    raw = df.set_index('报告日期')
    accounts = _build_accounts(raw)

    out = accounts.T
    out.index.name = '科目'
    out = out.rename(index=balance_sheet_aliases)
    # 如果别名映射造成重复行，合并（正常数据不会发生）
    out = out.groupby(level=0, sort=False).sum()
    out = out.apply(pd.to_numeric, errors='coerce').fillna(0.0)

    if verbose:
        print(f'[完成] 已获取 {stock_name}（{stock_code}）{len(out.columns)} 个年度：'
              f'{out.columns[0].year}~{out.columns[-1].year}')

    return out, stock_name


# ============================================================================
# 2. 资产资本表重构
# ============================================================================

def restructure_balance_sheet(df: pd.DataFrame) -> pd.DataFrame:
    """
    按第8章口径把标准资产负债表重构为资产资本表。

    返回的 DataFrame：
      - index 为项目（含明细、小计、合计、校验项）；
      - columns 为年度；
      - 金额单位为元。
    """
    columns = df.columns

    def g(name: str) -> pd.Series:
        """取科目；不存在则返回全 0。"""
        if name in df.index:
            s = df.loc[name]
            if isinstance(s, pd.DataFrame):
                s = s.sum(axis=0)
            return pd.to_numeric(s, errors='coerce').fillna(0.0)
        return _zeros(columns)

    rows: dict[str, pd.Series] = {}

    # ------------------------------------------------------------------
    # 资产端
    # ------------------------------------------------------------------
    # 1. 金融资产
    for name in asset_classification['金融资产']:
        rows[name] = g(name)
    rows['金融资产合计'] = sum(
        (rows[name] for name in asset_classification['金融资产']), _zeros(columns)
    )

    # 2. 长期股权投资
    rows['长期股权投资'] = g('长期股权投资')

    # 3. 营运资产
    for name in asset_classification['营运资产']:
        rows[name] = g(name)
    rows['营运资产合计'] = sum(
        (rows[name] for name in asset_classification['营运资产']), _zeros(columns)
    )

    # 4. 营运负债
    for name in asset_classification['营运负债']:
        rows[name] = g(name)
    rows['营运负债合计'] = sum(
        (rows[name] for name in asset_classification['营运负债']), _zeros(columns)
    )

    rows['周转性经营投入'] = rows['营运资产合计'] - rows['营运负债合计']

    # 5. 长期经营资产
    for name in asset_classification['长期经营资产']:
        rows[name] = g(name)
    rows['减：递延所得税负债'] = g('递延所得税负债')
    rows['长期经营资产合计'] = (
        sum((rows[name] for name in asset_classification['长期经营资产']), _zeros(columns))
        - rows['减：递延所得税负债']
    )

    rows['经营资产'] = rows['长期经营资产合计'] + rows['周转性经营投入']
    rows['资产总额'] = (
        rows['金融资产合计'] + rows['长期股权投资'] + rows['经营资产']
    )

    # 报表合计数（用于校验与传统比率）
    report_assets = g('资产总计')
    report_liab_eq = g('负债和所有者权益总计')
    report_assets = report_assets.where(report_assets.abs() > EPS, report_liab_eq)
    report_liab_eq = report_liab_eq.where(report_liab_eq.abs() > EPS, report_assets)

    rows['流动资产合计'] = g('流动资产合计')
    rows['流动负债合计'] = g('流动负债合计')
    rows['负债合计'] = g('负债合计')
    rows['资产总计（报表数）'] = report_assets
    rows['负债和所有者权益总计（报表数）'] = report_liab_eq

    # 校验口径：
    #   重构后的“资产总额”已经把营运负债和递延所得税负债从资产/资本中剔除，
    #   因此不能直接与报表资产总计比较，而应与“报表总计 - 营运负债 - 递延所得税负债”比较。
    rows['调整后资产总计'] = (
        report_assets
        - rows['营运负债合计']
        - rows['减：递延所得税负债']
    )
    rows['分类差异（资产）'] = rows['调整后资产总计'] - rows['资产总额']
    rows['分类差异率（资产）'] = _div(rows['分类差异（资产）'], rows['调整后资产总计'])

    # ------------------------------------------------------------------
    # 资本端
    # ------------------------------------------------------------------
    # 6. 短期债务
    for name in capital_classification['短期债务']:
        rows[name] = g(name)
    rows['短期债务合计'] = sum(
        (rows[name] for name in capital_classification['短期债务']), _zeros(columns)
    )

    # 7. 长期债务
    for name in capital_classification['长期债务']:
        rows[name] = g(name)
    rows['长期债务合计'] = sum(
        (rows[name] for name in capital_classification['长期债务']), _zeros(columns)
    )

    rows['有息债务合计'] = rows['短期债务合计'] + rows['长期债务合计']

    # 8. 股东权益
    for name in capital_classification['股东权益']:
        rows[name] = g(name)
    for name in equity_deductions:
        rows[f'减：{name}'] = g(name)

    equity_calc = (
        sum((rows[name] for name in capital_classification['股东权益']), _zeros(columns))
        - sum((rows[f'减：{name}'] for name in equity_deductions), _zeros(columns))
    )
    equity_reported = g('所有者权益合计')

    # 书中把应付股利视为股东权益；标准报表的所有者权益合计通常不含它，
    # 因此比较基准要加上应付股利。
    equity_target = equity_reported + rows['应付股利']

    # 以“分项加总”为主；与调整后报表数差异超过 1% 时改用调整后报表数，避免遗漏特殊权益科目
    equity = equity_calc.where(equity_calc.abs() > EPS, equity_target)
    mismatch = (
        (equity_target.abs() > EPS)
        & ((equity_calc - equity_target).abs() > 0.01 * equity_target.abs())
    )
    equity = equity.where(~mismatch, equity_target)
    rows['股东权益合计'] = equity

    rows['长期资本'] = rows['长期债务合计'] + rows['股东权益合计']
    rows['资本总额'] = rows['短期债务合计'] + rows['长期资本']

    rows['调整后资本总计'] = (
        report_liab_eq
        - rows['营运负债合计']
        - rows['减：递延所得税负债']
    )
    rows['分类差异（资本）'] = rows['调整后资本总计'] - rows['资本总额']
    rows['分类差异率（资本）'] = _div(rows['分类差异（资本）'], rows['调整后资本总计'])

    result = pd.DataFrame(rows, index=columns)
    result.index.name = '年度'
    result = result.astype(float).fillna(0.0)
    result.attrs['line_order'] = list(rows.keys())
    return result


# ============================================================================
# 3. 结构与流动性指标
# ============================================================================

def _lfn_label(value, scale) -> str:
    """长期融资净值 → 策略标签（书中：负=激进，零=匹配，正=稳健）。"""
    if pd.isna(value) or pd.isna(scale) or abs(scale) <= EPS:
        return '不适用'
    if abs(value) <= MATCH_TOLERANCE * abs(scale):
        return '匹配'
    return '激进' if value < 0 else '稳健'


def _sfn_label(value, scale) -> str:
    """短期融资净值 → 策略标签（书中：负=稳健，零=匹配，正=激进）。"""
    if pd.isna(value) or pd.isna(scale) or abs(scale) <= EPS:
        return '不适用'
    if abs(value) <= MATCH_TOLERANCE * abs(scale):
        return '匹配'
    return '稳健' if value < 0 else '激进'


def _combine_strategy(lfn_label: str, sfn_label: str) -> str:
    if '不适用' in (lfn_label, sfn_label):
        return '不适用'
    if lfn_label == sfn_label:
        return f'{lfn_label}型'
    return f'混合型（长期{lfn_label}/短期{sfn_label}）'


def _asset_structure_type(row) -> str:
    if row['资产总额'] <= 0:
        return '不适用'
    if row.get('金融类公司指标', 0) > 0.30:
        return '金融类公司（口径不适用）'
    if row['经营资产'] <= 0:
        return '经营资产净额为负'
    if row['周转性经营投入'] < 0 and row['经营资产占比'] < 0.2:
        return '周转性经营投入为负'
    if row['经营资产占比'] >= 0.6:
        ltoa = row['长期经营资产占经营资产']
        turnover_ratio = row['周转性经营投入占经营资产']
        if pd.notna(ltoa) and ltoa >= 0.6:
            return '经营主导·重资产'
        if pd.notna(turnover_ratio) and turnover_ratio >= 0.6:
            return '经营主导·轻资产'
        return '经营主导·均衡'
    if row['长期股权投资占比'] >= 0.3:
        return '投资主导'
    if row['金融资产占比'] >= 0.3:
        return '金融主导'
    return '均衡型'


def _heavy_light(row) -> str:
    if row.get('金融类公司指标', 0) > 0.30:
        return '不适用（金融类公司）'
    if row['经营资产'] <= 0:
        return '不适用（经营资产≤0）'
    ltoa = row['长期经营资产占经营资产']
    turnover_ratio = row['周转性经营投入占经营资产']
    if pd.isna(ltoa):
        return '不适用'
    if ltoa >= 0.6:
        return '重资产'
    if pd.notna(turnover_ratio) and turnover_ratio >= 0.6:
        return '轻资产'
    return '均衡'


def _capital_structure_type(row) -> str:
    if row.get('金融类公司指标', 0) > 0.30:
        return '金融类公司（口径不适用）'
    debt = row['有息债务率']
    if pd.isna(debt):
        return '不适用'
    if debt >= 0.6:
        return '债务主导'
    if debt <= 0.4:
        return '股权主导'
    return '均衡型'


def _leverage_label(row) -> str:
    if row.get('金融类公司指标', 0) > 0.30:
        return '不适用（金融类公司）'
    lev = row['财务杠杆倍数']
    if pd.isna(lev):
        return '不适用'
    if lev <= 2:
        return '合理（≤2倍）'
    if lev <= 3:
        return '偏高（2~3倍）'
    return '过高（>3倍）'


def _structure_note(row) -> str:
    """结构指标的适用性提示。"""
    if row.get('金融类公司指标', 0) > 0.30:
        return '金融类公司，资产资本表口径不适用'
    if row['经营资产'] <= 0:
        return ('经营资产净额为负（周转性经营投入为负且绝对值超过长期经营资产），'
                '经营资产占比等指标失真；周转性经营投入为负可能体现供应链优势，需结合总额口径分析')
    if row['周转性经营投入'] < 0 and row['经营资产占比'] < 0.2:
        return '周转性经营投入为负，使经营资产净额偏低，经营资产占比等指标需谨慎'
    if row.get('金融业务资产占比', 0) > 0.10:
        return '含金融子公司，金融资产和负债口径需结合年报附注分析'
    if row['金融资产占比'] > 0.50:
        return '金融资产占比高，关注资金使用效率'
    return ''


def _turnover_rate_label(row) -> str:
    turnover = row['周转性经营投入']
    rate = row['周转性经营投入长期化率']
    if turnover <= 0:
        return '不适用（周转性经营投入≤0）'
    if pd.isna(rate):
        return '不适用'
    if rate > 1:
        return '稳健'
    if rate >= 0:
        return '匹配'
    return '激进（短融长投）'


def analyze(result: pd.DataFrame) -> pd.DataFrame:
    """计算资产结构、资本结构、流动性风险指标，并给出类型判断。"""
    df = result.copy()

    # ---------------- 资产类别结构 ----------------
    df['金融资产占比'] = _div(df['金融资产合计'], df['资产总额'])
    df['长期股权投资占比'] = _div(df['长期股权投资'], df['资产总额'])
    df['经营资产占比'] = _div(df['经营资产'], df['资产总额'])
    # 经营资产为负时，这两个内部结构比例没有经济意义，置为 NaN
    df['长期经营资产占经营资产'] = _div(
        df['长期经营资产合计'], df['经营资产'].where(df['经营资产'] > 0)
    )
    df['周转性经营投入占经营资产'] = _div(
        df['周转性经营投入'], df['经营资产'].where(df['经营资产'] > 0)
    )

    # ---------------- 资产期限结构 ----------------
    df['长期资产'] = df['长期经营资产合计'] + df['长期股权投资']
    df['短期资产'] = df['金融资产合计'] + df['周转性经营投入']
    df['长期资产占比'] = _div(df['长期资产'], df['资产总额'])
    df['短期资产占比'] = _div(df['短期资产'], df['资产总额'])

    # ---------------- 资本来源结构 ----------------
    df['债务资本'] = df['有息债务合计']
    df['有息债务率'] = _div(df['有息债务合计'], df['资本总额'])
    df['股权资本比率'] = _div(df['股东权益合计'], df['资本总额'])
    df['财务杠杆倍数'] = _div(df['资产总额'], df['股东权益合计'])

    # ---------------- 资本期限结构 ----------------
    df['长期资本占比'] = _div(df['长期资本'], df['资本总额'])
    df['短期资本占比'] = _div(df['短期债务合计'], df['资本总额'])

    # 金融类公司判断指标（供流动性策略与类型判断使用，详细提示在后面统一生成）
    # 分母用“报表资产总计”，而不是扣除了营运负债后的重构资产总额
    asset_base = df['资产总计（报表数）'].where(
        df['资产总计（报表数）'].abs() > EPS, df['资产总额']
    )
    df['金融类公司指标'] = _div(df['发放贷款及垫款'].abs(), asset_base)

    # ---------------- 流动性：长期/短期融资净值 ----------------
    df['长期融资净值'] = (
        df['长期资本']
        - df['长期经营资产合计']
        - df['长期股权投资']
        - df['周转性经营投入']
    )
    df['短期融资净值'] = df['短期债务合计'] - df['金融资产合计']

    strategies = df.apply(
        lambda r: pd.Series(
            {
                '长期融资策略': _lfn_label(r['长期融资净值'], r['资本总额']),
                '短期融资策略': _sfn_label(r['短期融资净值'], r['资本总额']),
            }
        ),
        axis=1,
    )
    df = pd.concat([df, strategies], axis=1)
    df['资产资本结构类型'] = [
        _combine_strategy(l, s)
        for l, s in zip(df['长期融资策略'], df['短期融资策略'])
    ]
    # 金融类公司的资产资本表口径不适用，融资策略也一并标注为不适用
    fin_mask = df['金融类公司指标'] > 0.30
    for col in ('长期融资策略', '短期融资策略', '资产资本结构类型'):
        df.loc[fin_mask, col] = '不适用（金融类公司）'

    # ---------------- 周转性经营投入长期化率 ----------------
    numerator = df['长期资本'] - df['长期经营资产合计'] - df['长期股权投资']
    df['周转性经营投入长期化率'] = _div(
        numerator, df['周转性经营投入'].where(df['周转性经营投入'] > 0)
    )
    df['周转性经营投入长期化率判断'] = df.apply(_turnover_rate_label, axis=1)

    # ---------------- 传统指标（对比用） ----------------
    # 注意：传统营运资本是教材/第1版口径（流动资产 - 流动负债），
    # 与第2版的“周转性经营投入”（营运资产 - 营运负债）不是同一个概念，故保留原名。
    # 书中万华案例：速动资产 = 流动资产 - 存货
    df['速动资产'] = df['流动资产合计'] - df['存货']
    df['流动比率'] = _div(df['流动资产合计'], df['流动负债合计'])
    df['速动比率'] = _div(df['速动资产'], df['流动负债合计'])
    df['传统营运资本'] = (
        df['流动资产合计'] - df['流动负债合计']
    ).where(
        (df['流动资产合计'].abs() > EPS) | (df['流动负债合计'].abs() > EPS)
    )

    # ---------------- 金融业务提示 ----------------
    fin_hint = (
        df['发放贷款及垫款'].abs()
        + df['拆出资金'].abs()
        + df['买入返售金融资产'].abs()
    )
    df['金融业务资产占比'] = _div(fin_hint, asset_base)
    df['口径提示'] = np.where(
        df['金融类公司指标'] > 0.30,
        '疑似金融类公司，资产资本表口径不适用，建议使用银行/保险专用分析框架',
        np.where(
            df['金融业务资产占比'] > 0.10,
            '含金融子公司，金融资产和负债口径需结合年报附注分析',
            '',
        ),
    )

    # ---------------- 类型判断 ----------------
    df['资产结构类型'] = df.apply(_asset_structure_type, axis=1)
    df['轻资产/重资产判断'] = df.apply(_heavy_light, axis=1)
    df['资本结构类型'] = df.apply(_capital_structure_type, axis=1)
    df['财务杠杆判断'] = df.apply(_leverage_label, axis=1)

    # ---------------- 结构指标提示 ----------------
    # 周转性经营投入为负且绝对值超过长期经营资产时，经营资产净额会变成负数，
    # 此时“经营资产占比”“长期经营资产占经营资产”等比例会失真。
    df['结构指标提示'] = df.apply(_structure_note, axis=1)

    # ---------------- 趋势变化 ----------------
    diff_specs = [
        ('经营资产占比', '经营资产占比变化(pp)', 100.0),
        ('有息债务率', '有息债务率变化(pp)', 100.0),
        ('股权资本比率', '股权资本比率变化(pp)', 100.0),
        ('财务杠杆倍数', '财务杠杆变化(倍)', 1.0),
        ('周转性经营投入长期化率', '周转性经营投入长期化率变化(pp)', 100.0),
    ]
    for source, target, multiplier in diff_specs:
        # 索引按年度降序：diff(-1) = 本年 - 上年
        df[target] = df[source].diff(-1) * multiplier

    return df


# ============================================================================
# 4. 结论与风险提示
# ============================================================================

def _risk_flags(row, df: pd.DataFrame) -> list[str]:
    flags: list[str] = []

    if row.get('金融类公司指标', 0) > 0.30:
        return ['金融类公司，资产资本表口径不适用，建议使用银行/保险专用分析框架']

    capital = row['资本总额']
    lfn = row['长期融资净值']
    if pd.notna(capital) and abs(capital) > EPS and lfn < -MATCH_TOLERANCE * abs(capital):
        flags.append('存在短融长投（长期融资净值为负）')

    lev = row['财务杠杆倍数']
    if pd.notna(lev) and lev > 2:
        flags.append(f'财务杠杆 {lev:.2f} 倍，高于书中建议的 2 倍')

    debt = row['有息债务率']
    if pd.notna(debt) and debt > 0.6:
        flags.append(f'有息债务率 {debt:.2%}，债务负担偏重')

    if row['周转性经营投入'] < 0:
        flags.append('周转性经营投入为负，需区分供应链优势与支付压力')

    cur = row['流动比率']
    if pd.notna(cur) and cur < 1 and lfn < 0:
        flags.append('流动比率低于 1 且存在短融长投，短期偿债压力较大')

    diff_rate = row['分类差异率（资产）']
    if pd.notna(diff_rate) and abs(diff_rate) > 0.01:
        flags.append('资产分类差异超过 1%，可能含未分类科目或金融子公司')

    note = row.get('结构指标提示', '')
    if note:
        flags.append(note)

    if row['资产总额'] > 0:
        if row['在建工程'] / row['资产总额'] > 0.20:
            flags.append('在建工程占比高，关注转固进度')
        if row['商誉'] / row['资产总额'] > 0.10:
            flags.append('商誉占比高，关注减值风险')

    return flags


def _liquidity_text(row) -> str:
    return (
        f"长期融资净值 {_money(row['长期融资净值'])}（{row['长期融资策略']}）；"
        f"短期融资净值 {_money(row['短期融资净值'])}（{row['短期融资策略']}）；"
        f"周转性经营投入长期化率 {_pct(row['周转性经营投入长期化率'])}；"
        f"流动比率 {_num_text(row['流动比率'])}；"
        f"速动比率 {_num_text(row['速动比率'])}"
    )


def build_conclusion(analyzed: pd.DataFrame) -> pd.DataFrame:
    """生成分年度结论表。"""
    records = []
    for year, row in analyzed.iterrows():
        year_text = year.strftime('%Y-%m-%d') if hasattr(year, 'strftime') else str(year)

        if row['金融类公司指标'] > 0.30:
            asset_text = (
                f"发放贷款及垫款/资产总额 {_pct(row['金融类公司指标'])}，"
                f"{row['资产结构类型']}"
            )
        elif row['经营资产'] <= 0:
            asset_text = (
                f"经营资产净额 {_money(row['经营资产'])}（为负），"
                f"金融资产占比 {_pct(row['金融资产占比'])}，"
                f"{row['资产结构类型']}；{row['结构指标提示']}"
            )
        else:
            asset_text = (
                f"经营资产占比 {_pct(row['经营资产占比'])}，"
                f"其中长期经营资产占经营资产 {_pct(row['长期经营资产占经营资产'])}，"
                f"{row['资产结构类型']}"
            )
            if row['结构指标提示']:
                asset_text += f"；{row['结构指标提示']}"

        records.append(
            {
                '年度': year_text,
                '资产结构': asset_text,
                '资本结构': (
                    f"有息债务率 {_pct(row['有息债务率'])}，"
                    f"股权资本比率 {_pct(row['股权资本比率'])}，"
                    f"财务杠杆 {_num_text(row['财务杠杆倍数'])} 倍，"
                    f"{row['资本结构类型']}"
                ),
                '流动性': _liquidity_text(row),
                '风险提示': '；'.join(_risk_flags(row, analyzed)) or '未发现明显风险信号',
                '数据校验': (
                    f"资产分类差异 {_money(row['分类差异（资产）'])}；"
                    f"资本分类差异 {_money(row['分类差异（资本）'])}"
                ),
            }
        )
    return pd.DataFrame(records)


# ============================================================================
# 5. 可选：营运效率（第10章辅助指标）
# ============================================================================

def fetch_income_data(stock_code: str, years: int = DEFAULT_YEARS, raw_df=None):
    """获取利润表中的营业收入与营业成本，用于周转率计算。"""
    if raw_df is None:
        raw_df = ak.stock_profit_sheet_by_report_em(symbol=stock_code)
    df = raw_df
    if df is None or df.empty:
        raise RuntimeError('未获取到利润表数据')

    # 同样先把利润表英文字段重命名为中文
    df = df.rename(
        columns={**column_mapping, **report_meta_mapping}
    ).copy()

    df['报告日期'] = pd.to_datetime(df['报告日期'], errors='coerce')
    df = df.dropna(subset=['报告日期'])
    df = df[df['报告日期'].dt.month == 12]
    if '更新日期' in df.columns:
        df['更新日期'] = pd.to_datetime(df['更新日期'], errors='coerce')
        df = df.sort_values(['报告日期', '更新日期'], ascending=[False, True])
    else:
        df = df.sort_values('报告日期', ascending=False)
    df = df.drop_duplicates('报告日期', keep='last')
    df = df.sort_values('报告日期', ascending=False).head(years + 1)
    df = df.set_index('报告日期')

    revenue = _coalesce(df, '营业收入', '营业总收入')
    cost = _coalesce(df, '营业成本')

    out = pd.DataFrame({'营业收入': revenue, '营业成本': cost})
    out.index.name = '年度'
    return out


def compute_turnover(balance_df: pd.DataFrame, income_df: pd.DataFrame) -> pd.DataFrame:
    """
    计算应收账款、存货、应付账款周转率与周转天数。

    公式（第10章10.3.3）：
      应收账款周转率 = 营业收入 / 平均应收账款
      存货周转率     = 营业成本 / 平均存货
      应付账款周转率 = 营业成本 / 平均应付账款（采购成本以营业成本近似）
      营业周期       = 存货周转天数 + 应收账款周转天数
      现金周期       = 营业周期 - 应付账款周转天数
    """
    years = list(balance_df.index)
    income = income_df.reindex(years)

    def get(name: str) -> pd.Series:
        if name in balance_df.columns:
            return pd.to_numeric(balance_df[name], errors='coerce').fillna(0.0)
        return _zeros(balance_df.index)

    # 经营性应收/应付：含票据、账款、应收款项融资
    ar = get('应收账款') + get('应收票据') + get('应收票据及应收账款') + get('应收款项融资')
    inventory = get('存货')
    ap = get('应付账款') + get('应付票据') + get('应付票据及应付账款')

    def average(series: pd.Series) -> pd.Series:
        """平均余额：本年与上年平均；缺上年时用本年。"""
        prev = series.shift(-1)  # 索引降序，下一行是上一年
        return (series + prev) / 2.0
        # 注：最早年度 prev 为 NaN，下面用 fillna 回退到期末数

    avg_ar = average(ar)
    avg_ar = avg_ar.where(avg_ar.notna(), ar)
    avg_inv = average(inventory)
    avg_inv = avg_inv.where(avg_inv.notna(), inventory)
    avg_ap = average(ap)
    avg_ap = avg_ap.where(avg_ap.notna(), ap)

    revenue = pd.to_numeric(income['营业收入'], errors='coerce')
    cost = pd.to_numeric(income['营业成本'], errors='coerce')

    df = pd.DataFrame(index=balance_df.index)
    df['营业收入'] = revenue
    df['营业成本'] = cost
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

    return df


# ============================================================================
# 6. Excel 输出
# ============================================================================

# 资产资本表的行顺序（也是导出表1的列顺序）
BALANCE_LINE_ORDER = [
    # 金融资产
    '货币资金',
    '交易性金融资产',
    '衍生金融资产',
    '应收利息',
    '应收股利',
    '发放贷款及垫款',
    '拆出资金',
    '买入返售金融资产',
    '可供出售金融资产',
    '持有至到期投资',
    '债权投资',
    '其他债权投资',
    '投资性房地产',
    '其他权益工具投资',
    '其他非流动金融资产',
    '持有待售资产',
    '一年内到期的非流动资产',
    '金融资产合计',
    # 长期股权投资
    '长期股权投资',
    # 营运资产
    '应收票据',
    '应收账款',
    '应收票据及应收账款',
    '应收款项融资',
    '预付款项',
    '其他应收款',
    '存货',
    '合同资产',
    '其他流动资产',
    '长期应收款',
    '营运资产合计',
    # 营运负债
    '应付票据',
    '应付账款',
    '应付票据及应付账款',
    '预收款项',
    '合同负债',
    '应付手续费及佣金',
    '应付职工薪酬',
    '应交税费',
    '其他应付款',
    '长期应付职工薪酬',
    '预计负债',
    '递延收益',
    '递延收益—流动负债',
    '专项应付款',
    '其他流动负债',
    '其他非流动负债',
    '营运负债合计',
    '周转性经营投入',
    # 长期经营资产
    '固定资产',
    '在建工程',
    '工程物资',
    '固定资产清理',
    '生产性生物资产',
    '油气资产',
    '使用权资产',
    '无形资产',
    '开发支出',
    '商誉',
    '长期待摊费用',
    '递延所得税资产',
    '减：递延所得税负债',
    '其他非流动资产',
    '长期经营资产合计',
    '经营资产',
    '资产总额',
    '资产总计（报表数）',
    '调整后资产总计',
    '分类差异（资产）',
    '分类差异率（资产）',
    # 资本
    '短期借款',
    '交易性金融负债',
    '衍生金融负债',
    '应付利息',
    '应付短期债券',
    '一年内到期的非流动负债',
    '持有待售负债',
    '卖出回购金融资产款',
    '向中央银行借款',
    '拆入资金',
    '短期债务合计',
    '长期借款',
    '应付债券',
    '租赁负债',
    '长期应付款',
    '长期债务合计',
    '有息债务合计',
    # 股东权益
    '实收资本(或股本)',
    '其他权益工具',
    '资本公积',
    '减：库存股',
    '其他综合收益',
    '专项储备',
    '盈余公积',
    '一般风险准备',
    '未分配利润',
    '应付股利',
    '外币报表折算差额',
    '未确认的投资损失',
    '少数股东权益',
    '股东权益合计',
    '长期资本',
    '资本总额',
    '负债和所有者权益总计（报表数）',
    '调整后资本总计',
    '分类差异（资本）',
    '分类差异率（资本）',
    # 传统指标辅助
    '流动资产合计',
    '流动负债合计',
    '负债合计',
]

_LINE_CATEGORY = {}
for _category, _names in asset_classification.items():
    for _name in _names:
        _LINE_CATEGORY[_name] = _category
for _category, _names in capital_classification.items():
    for _name in _names:
        _LINE_CATEGORY[_name] = _category
_LINE_CATEGORY.update(
    {
        '金融资产合计': '金融资产',
        '营运资产合计': '营运资产',
        '营运负债合计': '营运负债',
        '周转性经营投入': '周转性经营投入',
        '长期经营资产合计': '长期经营资产',
        '经营资产': '经营资产',
        '资产总额': '资产',
        '资产总计（报表数）': '校验',
        '调整后资产总计': '校验',
        '分类差异（资产）': '校验',
        '分类差异率（资产）': '校验',
        '短期债务合计': '短期债务',
        '长期债务合计': '长期债务',
        '有息债务合计': '债务资本',
        '股东权益合计': '股东权益',
        '长期资本': '长期资本',
        '资本总额': '资本',
        '负债和所有者权益总计（报表数）': '校验',
        '调整后资本总计': '校验',
        '分类差异（资本）': '校验',
        '分类差异率（资本）': '校验',
        '流动资产合计': '传统指标',
        '流动负债合计': '传统指标',
        '负债合计': '传统指标',
        '减：递延所得税负债': '长期经营资产（减项）',
        '减：库存股': '股东权益（减项）',
        '应付股利': '股东权益',
    }
)


def _build_info_sheet(stock_name: str, stock_code: str, analyzed: pd.DataFrame) -> pd.DataFrame:
    years = analyzed.index
    year_text = f'{years[-1].year}~{years[0].year}' if len(years) else ''
    rows = [
        ('分析对象', f'{stock_name}（{stock_code}）'),
        ('分析年度', year_text),
        ('数据来源', 'akshare.stock_balance_sheet_by_report_em（东方财富年报数据）'),
        ('金额单位', '亿元（原始数据为元，导出时除以 1e8）'),
        ('重构公式', '资产 = 金融资产 + 长期股权投资 + 经营资产；经营资产 = 长期经营资产 + 周转性经营投入；周转性经营投入 = 营运资产 - 营运负债'),
        ('资本公式', '资本 = 短期债务 + 长期债务 + 股东权益；长期资本 = 长期债务 + 股东权益'),
        ('流动性指标', '长期融资净值 = 长期资本 - 长期经营资产 - 长期股权投资 - 周转性经营投入；短期融资净值 = 短期债务 - 金融资产'),
        ('周转性经营投入长期化率', '（长期资本 - 长期经营资产 - 长期股权投资）/ 周转性经营投入；仅当周转性经营投入 > 0 时有意义'),
        ('传统指标', '流动比率 = 流动资产 / 流动负债；速动比率 =（流动资产 - 存货）/ 流动负债；传统营运资本 = 流动资产 - 流动负债'),
        ('分类口径', '依据《财务报表分析与股票估值》第2版第8章表8-2、表8-3；新准则科目按经济实质归入对应类别'),
        ('重要提示1', '金融类公司、含金融子公司的公司，或存在大量未分类特殊科目的公司，资产资本表口径可能失真，请结合年报附注分析'),
        ('重要提示2', '“短期融资净值”公式中的短期波动性周转性经营投入需求，按书中做法近似为 0（将全部周转性经营投入视为长期资金需求）'),
        ('重要提示3', '“一年内到期的非流动资产”“持有待售资产”按表8-3归入金融资产；若公司实际情况不同，可在 mod_00 中调整分类'),
        ('风险判断阈值', '财务杠杆 ≤2 倍为合理；有息债务率 ≤40% 为股权主导，40%~60% 为均衡，>60% 为债务主导；这些阈值是分析参考，不是绝对标准'),
        ('结构判断阈值', '经营资产占比≥60%为经营主导；长期股权投资占比≥30%为投资主导；金融资产占比≥30%为金融主导；长期经营资产/经营资产≥60%为重资产，周转性经营投入/经营资产≥60%为轻资产；均为分析参考'),
        ('流动性判断阈值', '长期融资净值<0为激进（短融长投）、≈0为匹配、>0为稳健；短期融资净值<0为稳健、≈0为匹配、>0为激进；周转性经营投入长期化率>100%为稳健、0~100%为匹配、<0为激进'),
        ('数据校验', '重构资产总额已扣除营运负债和递延所得税负债，因此校验口径为：调整后资产总计 = 报表资产总计 - 营运负债 - 递延所得税负债；分类差异 = 调整后总计 - 重构总计，差异率超过 1% 时会在结论表中提示'),
        ('重要提示4', '资产资本表的“资产总额”是净额口径（营运负债已作为营运资产的减项），因此通常小于标准资产负债表的资产总计；两者差额约等于营运负债 + 递延所得税负债'),
        ('重要提示5', '应付利息、应付股利：新准则数据源的“其他应付款”通常已包含这两项。本模块按书中口径，将应付利息从其他应付款中剔除后计入短期债务，将应付股利剔除后计入股东权益，以避免重复计算'),
        ('重要提示6', '“减：库存股”“减：递延所得税负债”在表中以正数展示，计算合计时作为减项处理'),
    ]
    return pd.DataFrame(rows, columns=['项目', '说明'])


def _line_category(name: str) -> str:
    return _LINE_CATEGORY.get(name, '')


def _is_ratio_column(name: str) -> bool:
    """判断是否为比例/倍数/天数类列（这类列不换算为亿元）。

    注意：不能用裸“周转”作为关键词，否则“周转性经营投入”这个金额列
    会被误判为比例列而不做亿元换算。
    """
    ratio_keywords = ('占比', '占', '率', '比率', '倍数', '周转率', '天数', '周期')
    return any(k in str(name) for k in ratio_keywords)


def _scale_table(df: pd.DataFrame, mode: str = 'mixed') -> pd.DataFrame:
    """把金额列从“元”换算为“亿元”。比例、倍数、天数、文本列保持不变。"""
    out = df.copy()
    for col in out.columns:
        if not pd.api.types.is_numeric_dtype(out[col]):
            continue
        if mode == 'money' or not _is_ratio_column(str(col)):
            out[col] = out[col] / MONEY_SCALE
    return out


def _scale_balance_table(df: pd.DataFrame) -> pd.DataFrame:
    """资产资本表是“行=项目、列=年度”的方向，需要按行判断是否为金额行。"""
    out = df.copy()
    ratio_rows = {'分类差异率（资产）', '分类差异率（资本）'}
    for col in out.columns:
        if col == '类别' or not pd.api.types.is_numeric_dtype(out[col]):
            continue
        mask = ~out.index.isin(ratio_rows)
        out.loc[mask, col] = out.loc[mask, col] / MONEY_SCALE
    return out


def _number_format(column_name: str) -> str:
    name = str(column_name)
    if '变化(pp)' in name:
        return '0.00'
    # 次数/倍数/天数：不加百分号
    if '周转率' in name or '天数' in name or '周期' in name or '倍数' in name:
        return '0.00'
    # 流动比率、速动比率是倍数，不是百分比
    if '流动比率' in name or '速动比率' in name:
        return '0.00'
    # 其余“占比/率/比率”按百分比显示
    if _is_ratio_column(name):
        return '0.00%'
    return '#,##0.00;[Red]-#,##0.00'


def _style_sheet(ws, df: pd.DataFrame, has_index: bool = True,
                 mode: str = 'mixed', freeze: bool = True):
    """统一 Excel 样式：表头、边框、数字格式、列宽、冻结窗格。"""
    try:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:  # pragma: no cover
        return

    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    n_cols = len(df.columns) + (1 if has_index else 0)
    n_rows = len(df)

    # 表头
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
        if hasattr(cell.value, 'strftime'):
            cell.number_format = 'yyyy-mm-dd'

    # 数据区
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
                cell.alignment = Alignment(horizontal='right', vertical='center')
                if mode == 'money':
                    row_label = ws.cell(row=r, column=1).value if has_index else None
                    col_name = df.columns[c - 2] if has_index else df.columns[c - 1]
                    if row_label in ('分类差异率（资产）', '分类差异率（资本）'):
                        cell.number_format = '0.00%'
                    elif pd.api.types.is_numeric_dtype(df[col_name]):
                        cell.number_format = '#,##0.00;[Red]-#,##0.00'
                elif mode == 'mixed':
                    col_name = df.columns[c - 2] if has_index else df.columns[c - 1]
                    if pd.api.types.is_numeric_dtype(df[col_name]):
                        cell.number_format = _number_format(col_name)
                    else:
                        cell.alignment = Alignment(
                            horizontal='left', vertical='center', wrap_text=True
                        )
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

    # 列宽
    ws.column_dimensions['A'].width = 30 if has_index else 18
    for c in range(2 if has_index else 1, n_cols + 1):
        col_name = df.columns[c - 2] if has_index else df.columns[c - 1]
        width = 16
        if any(k in str(col_name) for k in ('类型', '判断', '策略', '提示')):
            width = 30
        elif '周转性经营投入' in str(col_name) or '占经营资产' in str(col_name):
            width = 24
        ws.column_dimensions[get_column_letter(c)].width = width

    if freeze:
        ws.freeze_panes = 'B2' if has_index else 'A2'
    ws.row_dimensions[1].height = 32
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False


def _style_text_sheet(ws, df: pd.DataFrame):
    """说明/结论表的样式：宽列、自动换行。"""
    try:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    except ImportError:  # pragma: no cover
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
        widths = [16, 46, 42, 60, 60, 40, 30, 30]
    from openpyxl.utils import get_column_letter
    for idx, width in enumerate(widths[:len(df.columns)], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.sheet_view.showGridLines = False


def export_results(
    df: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    output_dir: str | None = None,
    turnover: pd.DataFrame | None = None,
    verbose: bool = True,
) -> str:
    """
    输出资产资本分析 Excel。

    参数
    ----
    df : DataFrame
        analyze() 的结果。
    stock_code, stock_name : str
        股票代码与简称。
    output_dir : str | None
        输出目录；默认脚本目录下的 Analysis_res_02_资产资本分析。
    turnover : DataFrame | None
        可选的营运效率表。

    返回
    ----
    str
        输出文件路径。
    """
    base_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = output_dir or os.path.join(base_dir, 'Analysis_res_02_资产资本分析')
    os.makedirs(output_dir, exist_ok=True)

    safe_name = re.sub(r'[\\/:*?"<>|]', '_', str(stock_name))
    output_file = os.path.join(output_dir, f'{safe_name}_{stock_code}_资产资本分析.xlsx')

    # 表0：说明
    t0 = _build_info_sheet(stock_name, stock_code, df)

    # 表1：资产资本表
    # analyzed 的方向是“行=年度、列=项目”，导出表需要转置为“行=项目、列=年度”
    line_order = df.attrs.get('line_order', BALANCE_LINE_ORDER)
    line_order = [x for x in line_order if x in df.columns]
    t1 = df[line_order].T
    t1.insert(0, '类别', [_line_category(x) for x in line_order])
    t1.index.name = '项目'

    # 表2：资产类别结构
    t2 = pd.DataFrame(
        {
            '金融资产': df['金融资产合计'],
            '金融资产占比': df['金融资产占比'],
            '长期股权投资': df['长期股权投资'],
            '长期股权投资占比': df['长期股权投资占比'],
            '经营资产': df['经营资产'],
            '经营资产占比': df['经营资产占比'],
            '长期经营资产': df['长期经营资产合计'],
            '长期经营资产占经营资产': df['长期经营资产占经营资产'],
            '周转性经营投入': df['周转性经营投入'],
            '周转性经营投入占经营资产': df['周转性经营投入占经营资产'],
            '资产总额': df['资产总额'],
            '轻资产/重资产判断': df['轻资产/重资产判断'],
            '资产结构类型': df['资产结构类型'],
            '结构指标提示': df['结构指标提示'],
        }
    )
    t2.index.name = '年度'

    # 表3：资产期限结构
    t3 = pd.DataFrame(
        {
            '短期资产': df['短期资产'],
            '短期资产占比': df['短期资产占比'],
            '长期资产': df['长期资产'],
            '长期资产占比': df['长期资产占比'],
            '资产总额': df['资产总额'],
        }
    )
    t3.index.name = '年度'

    # 表4：资本结构
    t4 = pd.DataFrame(
        {
            '短期债务': df['短期债务合计'],
            '短期资本占比': df['短期资本占比'],
            '长期债务': df['长期债务合计'],
            '股东权益': df['股东权益合计'],
            '长期资本': df['长期资本'],
            '长期资本占比': df['长期资本占比'],
            '有息债务合计': df['有息债务合计'],
            '有息债务率': df['有息债务率'],
            '股权资本比率': df['股权资本比率'],
            '财务杠杆倍数': df['财务杠杆倍数'],
            '财务杠杆判断': df['财务杠杆判断'],
            '资本结构类型': df['资本结构类型'],
            '资本总额': df['资本总额'],
        }
    )
    t4.index.name = '年度'

    # 表5：流动性风险
    t5 = pd.DataFrame(
        {
            '长期融资净值': df['长期融资净值'],
            '长期融资策略': df['长期融资策略'],
            '短期融资净值': df['短期融资净值'],
            '短期融资策略': df['短期融资策略'],
            '资产资本结构类型': df['资产资本结构类型'],
            '周转性经营投入': df['周转性经营投入'],
            '周转性经营投入长期化率': df['周转性经营投入长期化率'],
            '周转性经营投入长期化率判断': df['周转性经营投入长期化率判断'],
            '流动比率': df['流动比率'],
            '速动比率': df['速动比率'],
            '速动资产': df['速动资产'],
            '传统营运资本': df['传统营运资本'],
            '流动资产合计': df['流动资产合计'],
            '流动负债合计': df['流动负债合计'],
            '口径提示': df['口径提示'],
        }
    )
    t5.index.name = '年度'

    # 表6：结论
    t6 = build_conclusion(df).set_index('年度') if len(df) else pd.DataFrame()

    # 表7：营运效率
    t7 = None
    if turnover is not None and not turnover.empty:
        t7 = turnover.copy()
        t7.index.name = '年度'

    # 金额统一换算为亿元（比例、倍数、天数、文本保持不变）
    t1 = _scale_balance_table(t1)
    t2 = _scale_table(t2, mode='mixed')
    t3 = _scale_table(t3, mode='mixed')
    t4 = _scale_table(t4, mode='mixed')
    t5 = _scale_table(t5, mode='mixed')
    if t7 is not None:
        t7 = _scale_table(t7, mode='mixed')

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        t0.to_excel(writer, sheet_name='0_分析说明', index=False)
        t1.to_excel(writer, sheet_name='1_资产资本表')
        t2.to_excel(writer, sheet_name='2_资产类别结构')
        t3.to_excel(writer, sheet_name='3_资产期限结构')
        t4.to_excel(writer, sheet_name='4_资本结构')
        t5.to_excel(writer, sheet_name='5_流动性风险')
        t6.to_excel(writer, sheet_name='6_结论')
        if t7 is not None:
            t7.to_excel(writer, sheet_name='7_营运效率')

        _style_text_sheet(writer.sheets['0_分析说明'], t0)
        _style_sheet(writer.sheets['1_资产资本表'], t1, has_index=True, mode='money')
        _style_sheet(writer.sheets['2_资产类别结构'], t2, has_index=True, mode='mixed')
        _style_sheet(writer.sheets['3_资产期限结构'], t3, has_index=True, mode='mixed')
        _style_sheet(writer.sheets['4_资本结构'], t4, has_index=True, mode='mixed')
        _style_sheet(writer.sheets['5_流动性风险'], t5, has_index=True, mode='mixed')
        _style_text_sheet(writer.sheets['6_结论'], t6.reset_index())
        if t7 is not None:
            _style_sheet(writer.sheets['7_营运效率'], t7, has_index=True, mode='mixed')

    if verbose:
        print(f'[完成] 分析完成！结果已保存至:\n{output_file}')
    return output_file


# ============================================================================
# 7. 主程序
# ============================================================================

def print_summary(analyzed: pd.DataFrame, stock_name: str, stock_code: str,
                  verbose: bool = True):
    """在控制台打印最新年度的核心结论。"""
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

    print('\n【资产结构】')
    if latest['金融类公司指标'] > 0.30:
        print(f"  发放贷款及垫款/资产总额: {_pct(latest['金融类公司指标'])}"
              f"（{latest['资产结构类型']}）")
    else:
        print(f"  经营资产占比: {_pct(latest['经营资产占比'])}（{latest['资产结构类型']}）")
        print(f"  长期经营资产占经营资产: {_pct(latest['长期经营资产占经营资产'])}")
        print(f"  周转性经营投入占经营资产: {_pct(latest['周转性经营投入占经营资产'])}")
        print(f"  金融资产占比: {_pct(latest['金融资产占比'])}；"
              f"长期股权投资占比: {_pct(latest['长期股权投资占比'])}")
    if latest['结构指标提示']:
        print(f"  提示: {latest['结构指标提示']}")

    print('\n【资本结构】')
    print(f"  有息债务率: {_pct(latest['有息债务率'])}（{latest['资本结构类型']}）")
    print(f"  股权资本比率: {_pct(latest['股权资本比率'])}")
    print(f"  财务杠杆: {_num_text(latest['财务杠杆倍数'])} 倍（{latest['财务杠杆判断']}）")

    print('\n【流动性风险】')
    print(f"  长期融资净值: {_money(latest['长期融资净值'])}（{latest['长期融资策略']}）")
    print(f"  短期融资净值: {_money(latest['短期融资净值'])}（{latest['短期融资策略']}）")
    print(f"  资产资本结构: {latest['资产资本结构类型']}")
    turnover_rate_text = _pct(latest['周转性经营投入长期化率'])
    if turnover_rate_text == '不适用':
        print(f"  周转性经营投入长期化率: {latest['周转性经营投入长期化率判断']}")
    else:
        print(f"  周转性经营投入长期化率: {turnover_rate_text}"
              f"（{latest['周转性经营投入长期化率判断']}）")
    print(f"  流动比率: {_num_text(latest['流动比率'])}；"
          f"速动比率: {_num_text(latest['速动比率'])}；"
          f"传统营运资本: {_money(latest['传统营运资本'])}")

    flags = _risk_flags(latest, analyzed)
    print('\n【风险提示】')
    if flags:
        for flag in flags:
            print(f'  [警告] {flag}')
    else:
        print('  未发现明显风险信号')

    diff_a = latest['分类差异（资产）']
    diff_c = latest['分类差异（资本）']
    print('\n【数据校验】')
    print(f"  资产分类差异: {_money(diff_a)}；资本分类差异: {_money(diff_c)}")
    if abs(diff_a) > 0.01 * max(abs(latest['资产总额']), 1):
        print('  [警告] 分类差异较大，可能含未分类科目或金融子公司，请结合年报附注分析。')


def run_with_data(
    raw_bs: pd.DataFrame,
    raw_income_for_turnover: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    verbose: bool = False,
    output_dir: str | None = None,
    export: bool = True,
):
    """
    供主控模块调用的入口：跳过 fetch，直接用已拉取的数据完成分析与导出。

    参数
    ----
    raw_bs : DataFrame
        fetch_data() 返回的资产负债表（index=科目, columns=年度Timestamp）。
    raw_income_for_turnover : DataFrame
        fetch_income_data() 返回的利润表（index=年度Timestamp, columns=[营业收入, 营业成本]）。
    stock_code, stock_name : str
    verbose : bool
        是否打印控制台结论（主控层已自己打印，传 False 即可）。
    output_dir : str | None
        可选的输出目录。

    返回
    ----
    analyzed : DataFrame
        analyze() 的结果（行=年度Timestamp, 列=项目）。
    conclusion : DataFrame
        build_conclusion() 的分年度结论。
    excel_path : str
        Excel 输出路径。
    turnover_df : DataFrame | None
        营运效率周转率表（供 mod_04 复用）。
    """
    restructured = restructure_balance_sheet(raw_bs)
    analyzed = analyze(restructured)

    turnover = None
    if raw_income_for_turnover is not None:
        try:
            turnover = compute_turnover(restructured, raw_income_for_turnover)
        except Exception:  # noqa: BLE001
            turnover = None

    excel_path = None
    if export:
        excel_path = export_results(
            analyzed, stock_code, stock_name,
            output_dir=output_dir, turnover=turnover,
            verbose=verbose,
        )
    conclusion = build_conclusion(analyzed)
    print_summary(analyzed, stock_name, stock_code, verbose=verbose)

    return analyzed, conclusion, excel_path, turnover


def main():
    user_input = input('请输入股票名称或代码: ').strip()
    stock_code = get_full_stock_code(user_input)
    if not stock_code:
        print('[错误] 无法识别股票代码，请检查输入是否正确。')
        return

    try:
        raw_df, stock_name = fetch_data(stock_code, years=DEFAULT_YEARS)

        turnover_income = None
        try:
            turnover_income = fetch_income_data(stock_code, years=DEFAULT_YEARS)
        except Exception as exc:  # noqa: BLE001
            print(f'[警告] 营运效率补充分析失败（不影响主分析）: {exc}')

        run_with_data(
            raw_df, turnover_income, stock_code, stock_name, verbose=True,
        )

    except Exception as exc:  # noqa: BLE001
        print(f'\n[错误] 分析过程中出现错误: {exc}')


if __name__ == '__main__':
    main()
