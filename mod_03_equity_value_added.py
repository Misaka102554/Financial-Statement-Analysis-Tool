# -*- coding: utf-8 -*-
"""
mod_03_equity_value_added.py
============================
模块3：股权价值增加表分析（对应《财务报表分析与股票估值》第1版第9章，
部分口径按第2版调整）

本模块完成以下工作：

1. 从 akshare 获取最近 N 年年报的利润表与资产负债表；
2. 按表 9-1 的口径把标准利润表重构为"股权价值增加表"：
       息税前经营利润   = 营业收入 - 营业成本 - 营业费用（税金及附加、销售、
                         管理、研发、经营/信用减值、资产处置、其他收益、
                         营业外收支）
       息税前金融资产收益 = 短期投资收益 + 利息收入 + 净敞口套期收益 +
                           公允价值变动净收益 + 汇兑净收益 + 其他综合收益
       息税前利润总额   = 息税前经营利润 + 息税前金融资产收益 + 长期股权投资收益
       实际所得税税率   = 所得税费用 /（税前利润 - 长期股权投资收益）
       税后真实财务费用 = 真实财务费用 ×（1 - 实际所得税税率）
       净利润          = 息税前利润总额 - 真实财务费用 - 所得税费用
       股权价值增加值   = 净利润 - 平均股权资本 × 股东预期回报率（默认 8%）
3. 按 9.2~9.9 节的分析口径，输出营业收入增长、毛利与毛利率、营业费用率、
   利润结构、财务成本负担率、实际所得税税率、EVA 等指标；
4. 给出分年度的结论与风险提示；
5. 输出多张 Excel 成果表。

作者说明
--------
- 金额原始单位为"元"，导出 Excel 时统一换算为"亿元"，便于阅读；
- 所有科目中文名统一在 mod_00_language_change.py 中维护；
- 东财标准利润表的字段与表 9-1 并非一一对应，本模块对无法直接取数的项目
  （如短期投资收益、汇兑净收益、其他综合收益）采用简化口径，并在
  "0_分析说明"表中明确披露。
"""

from __future__ import annotations

import os
import re

import akshare as ak
import numpy as np
import pandas as pd

from mod_00_language_change import (
    balance_sheet_mapping,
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
DEFAULT_EXPECTED_RETURN = 0.08   # 股东预期回报率（书中简化口径取 8%）
DEFAULT_TAX_RATE = 0.25          # 实际所得税税率缺失时的兜底值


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
    df = df.rename(columns={**column_mapping, **balance_sheet_mapping,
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


def fetch_data(stock_code: str, years: int = DEFAULT_YEARS, verbose: bool = True,
               income_raw=None, bs_raw=None):
    """
    获取并清洗利润表与资产负债表数据，用于股权价值增加表重构。

    参数
    ----
    stock_code : str
        带交易所前缀的代码，如 SH600519。
    years : int
        取最近多少个年报。多取 1 年用于"平均股权资本"计算。

    返回
    ----
    income_df : DataFrame
        index 为报告日期（降序），columns 为中文科目，金额单位为元。
    equity_series : Series
        index 为报告日期（降序），值为所有者权益合计（元）。
    stock_name : str
        股票简称。
    """
    if verbose:
        print(f'正在获取 {stock_code} 的利润表与资产负债表数据...')

    # 利润表：多取 1 年用于同比计算
    if income_raw is None:
        try:
            income_raw = ak.stock_profit_sheet_by_report_em(symbol=stock_code)
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(f'获取 {stock_code} 利润表失败：{exc}') from exc
    if income_raw is None or income_raw.empty:
        raise RuntimeError(f'{stock_code} 未返回利润表数据。')

    income_df = _clean_annual(income_raw, years + 1)

    stock_name = stock_code
    if '股票简称' in income_df.columns:
        names = income_df['股票简称'].dropna().astype(str)
        if not names.empty and names.iloc[0].strip():
            stock_name = names.iloc[0].strip()

    # 资产负债表：仅提取股东权益合计
    if bs_raw is None:
        try:
            bs_raw = ak.stock_balance_sheet_by_report_em(symbol=stock_code)
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(f'获取 {stock_code} 资产负债表失败：{exc}') from exc
    if bs_raw is None or bs_raw.empty:
        raise RuntimeError(f'{stock_code} 未返回资产负债表数据。')

    bs_df = _clean_annual(bs_raw, years + 1)
    equity_series = _coalesce(bs_df, '所有者权益合计', '归属于母公司所有者权益合计')

    # 只保留与利润表一致的报告期（避免对齐失败）
    common = income_df.index.intersection(equity_series.index)
    income_df = income_df.loc[common].sort_index(ascending=False)
    equity_series = equity_series.loc[common].sort_index(ascending=False)

    if verbose:
        print(f'[完成] 已获取 {stock_name}（{stock_code}）{len(income_df)} 个年度：'
              f'{income_df.index[-1].year}~{income_df.index[0].year}')

    return income_df, equity_series, stock_name


# ============================================================================
# 2. 股权价值增加表重构（表 9-1）
# ============================================================================

def restructure_eva_table(
    income_df: pd.DataFrame,
    equity_series: pd.Series,
    expected_return: float = DEFAULT_EXPECTED_RETURN,
) -> pd.DataFrame:
    """
    按表 9-1 把标准利润表重构为股权价值增加表。

    返回的 DataFrame：
      - index 为报告日期（降序）；
      - columns 为按表 9-1 编号的项目，金额单位为元；
      - 比例类（税率、费用率）为小数（如 0.25 表示 25%）。
    """
    df = income_df.copy()

    rows: dict[str, pd.Series] = {}

    # ------------------------------------------------------------------
    # (1)~(21) 经营活动
    # ------------------------------------------------------------------
    rows['(1)营业收入'] = _coalesce(df, '营业总收入', '营业收入')
    rows['(2)营业成本'] = _coalesce(df, '营业成本')
    rows['(6)税金及附加'] = _coalesce(df, '税金及附加')
    rows['(8)销售费用'] = _coalesce(df, '销售费用')
    rows['(10)管理费用'] = _coalesce(df, '管理费用')
    rows['(12)研发费用'] = _coalesce(df, '研发费用')
    # 表 9-1：(14)经营资产减值损失，(15)信用减值损失
    # 东财标准利润表："资产减值损失"为合并口径，简化作为 (14)
    rows['(14)经营资产减值损失'] = _coalesce(df, '资产减值损失')
    rows['(15)信用减值损失'] = _coalesce(df, '信用减值损失')
    rows['(17)资产处置收益'] = _coalesce(df, '资产处置收益')
    rows['(18)其他收益'] = _coalesce(df, '其他收益')
    rows['(19)营业外收入'] = _coalesce(df, '营业外收入')
    rows['(20)营业外支出'] = _coalesce(df, '营业外支出')

    # (22)息税前经营利润
    # = (1)-(2)-(6)-(8)-(10)-(12)-(14)-(15)+(17)+(18)+(19)-(20)
    rows['(22)息税前经营利润'] = (
        rows['(1)营业收入'] - rows['(2)营业成本'] - rows['(6)税金及附加']
        - rows['(8)销售费用'] - rows['(10)管理费用'] - rows['(12)研发费用']
        - rows['(14)经营资产减值损失'] - rows['(15)信用减值损失']
        + rows['(17)资产处置收益'] + rows['(18)其他收益']
        + rows['(19)营业外收入'] - rows['(20)营业外支出']
    )

    # ------------------------------------------------------------------
    # (26)~(31) 金融资产收益
    # ------------------------------------------------------------------
    # 书中：(26)短期投资收益；(27)利息收入；(28)净敞口套期收益；
    #      (29)公允价值变动净收益；(30)汇兑净收益；(31)其他综合收益
    # 东财标准利润表：没有"短期投资收益""汇兑净收益""其他综合收益"独立字段。
    # 简化口径：
    #   (26)短期投资收益 ≈ 投资收益 - 对联营/合营企业的投资收益
    #   (27)利息收入 ≈ 财务费用附注中的利息收入（东财利润表 FE_INTEREST_INCOME）
    #   (30)汇兑净收益 ≈ 0（未单独披露）
    #   (31)其他综合收益 ≈ 0（属权益项目，非利润表项目）
    invest_income = _coalesce(df, '投资收益')
    long_equity_invest = _coalesce(df, '对联营企业和合营企业的投资收益')
    rows['(26)短期投资收益'] = invest_income - long_equity_invest
    rows['(27)利息收入'] = _coalesce(df, '利息收入')
    rows['(28)净敞口套期收益'] = _coalesce(df, '净敞口套期收益')
    rows['(29)公允价值变动净收益'] = _coalesce(df, '公允价值变动收益')
    rows['(30)汇兑净收益'] = _zeros(df.index)
    rows['(31)其他综合收益'] = _zeros(df.index)

    # (32)息税前金融资产收益 = (26)+(27)+(28)+(29)+(30)+(31)
    rows['(32)息税前金融资产收益'] = (
        rows['(26)短期投资收益'] + rows['(27)利息收入'] + rows['(28)净敞口套期收益']
        + rows['(29)公允价值变动净收益'] + rows['(30)汇兑净收益'] + rows['(31)其他综合收益']
    )

    # (36)长期股权投资收益
    rows['(36)长期股权投资收益'] = long_equity_invest

    # (38)息税前利润总额 = (22)+(32)+(36)
    rows['(38)息税前利润总额'] = (
        rows['(22)息税前经营利润'] + rows['(32)息税前金融资产收益']
        + rows['(36)长期股权投资收益']
    )

    # ------------------------------------------------------------------
    # (41)~(48) 税前/税后利润与所得税
    # ------------------------------------------------------------------
    # 书中 9.7 节：真实财务费用 = 标准利润表中的财务费用 + 利息收入
    finance_expense = _coalesce(df, '财务费用')
    rows['(41)真实财务费用'] = finance_expense + rows['(27)利息收入']

    # (45)税前利润 = (38)-(41)
    rows['(45)税前利润'] = rows['(38)息税前利润总额'] - rows['(41)真实财务费用']

    # (46)减：所得税
    rows['(46)减：所得税'] = _coalesce(df, '所得税费用')

    # (47)实际所得税税率 = (46)/((45)-(36))×100%
    # 长期股权投资收益已在被投资单位缴税，从分母中剔除。
    denominator = rows['(45)税前利润'] - rows['(36)长期股权投资收益']
    tax_rate = _div(rows['(46)减：所得税'], denominator)
    tax_rate = tax_rate.fillna(DEFAULT_TAX_RATE).clip(0, 1)
    # 当税前利润与长期股权投资收益同向且差异极小时，兜底为法定税率
    tax_rate = tax_rate.where(
        denominator.abs() > EPS, DEFAULT_TAX_RATE
    )
    rows['(47)实际所得税税率'] = tax_rate

    # (23)经营利润所得税 = (22)×(47)
    rows['(23)经营利润所得税'] = rows['(22)息税前经营利润'] * rows['(47)实际所得税税率']
    # (24)息前税后经营利润 = (22)-(23)
    rows['(24)息前税后经营利润'] = rows['(22)息税前经营利润'] - rows['(23)经营利润所得税']

    # (33)金融资产收益所得税 = (32)×(47)
    rows['(33)金融资产收益所得税'] = rows['(32)息税前金融资产收益'] * rows['(47)实际所得税税率']
    # (34)息前税后金融资产收益 = (32)-(33)
    rows['(34)息前税后金融资产收益'] = (
        rows['(32)息税前金融资产收益'] - rows['(33)金融资产收益所得税']
    )

    # (39)息前税后利润总额 = (24)+(34)+(36)
    rows['(39)息前税后利润总额'] = (
        rows['(24)息前税后经营利润'] + rows['(34)息前税后金融资产收益']
        + rows['(36)长期股权投资收益']
    )

    # (42)财务费用抵税效应 = (41)×(47)
    rows['(42)财务费用抵税效应'] = rows['(41)真实财务费用'] * rows['(47)实际所得税税率']
    # (43)税后真实财务费用 = (41)-(42)
    rows['(43)税后真实财务费用'] = rows['(41)真实财务费用'] - rows['(42)财务费用抵税效应']

    # (48)净利润 = (45)-(46)
    rows['(48)净利润'] = rows['(45)税前利润'] - rows['(46)减：所得税']

    # ------------------------------------------------------------------
    # (49)~(50) 股权资本成本与股权价值增加值
    # ------------------------------------------------------------------
    # 股权资本 = 平均股东权益（期初 + 期末）/2；索引降序，上一行即下一年
    prev_equity = equity_series.shift(-1)
    avg_equity = (equity_series + prev_equity) / 2.0
    avg_equity = avg_equity.where(avg_equity.notna(), equity_series)
    avg_equity.name = '平均股东权益'

    rows['平均股东权益'] = avg_equity
    # (49)股权资本成本 = 平均股权资本 × 股东预期回报率
    rows['(49)股权资本成本'] = avg_equity * expected_return
    # (50)股权价值增加值 = (48)-(49)
    rows['(50)股权价值增加值'] = rows['(48)净利润'] - rows['(49)股权资本成本']

    result = pd.DataFrame(rows, index=df.index)
    result.index.name = '年度'
    result = result.astype(float)
    result['股东预期回报率'] = expected_return
    result.attrs['line_order'] = list(rows.keys())
    return result


# ============================================================================
# 3. 分析指标
# ============================================================================

def _eva_label(value) -> str:
    if pd.isna(value):
        return '不适用'
    if value > EPS:
        return '创造价值'
    if value < -EPS:
        return '损毁价值'
    return '仅达预期'


def _growth_label(value) -> str:
    if pd.isna(value):
        return '不适用'
    if value > 0.20:
        return '高速成长'
    if value > 0.05:
        return '稳定成长'
    if value >= -0.05:
        return '基本稳定'
    return '衰退'


def _margin_label(value) -> str:
    """毛利率判断（9.4.2 节：<15% 过度竞争；15%~25% 高度竞争；>25% 竞争格局好）。"""
    if pd.isna(value):
        return '不适用'
    if value >= 0.25:
        return '竞争格局较好'
    if value >= 0.15:
        return '高度竞争'
    return '过度竞争'


def analyze(result: pd.DataFrame) -> pd.DataFrame:
    """计算营业收入增长、毛利、费用率、利润结构、EVA 等指标。"""
    df = result.copy()

    # ---------------- 派生金额（表 9-1 比例项） ----------------
    df['(4)毛利'] = df['(1)营业收入'] - df['(2)营业成本']

    # ---------------- 营业收入分析（9.2 节） ----------------
    df['营业收入同比增长率'] = df['(1)营业收入'].pct_change(periods=-1)
    df['营业收入类型'] = df['营业收入同比增长率'].apply(_growth_label)

    # ---------------- 毛利与毛利率（9.3~9.4 节） ----------------
    df['(3)营业成本率'] = _div(df['(2)营业成本'], df['(1)营业收入'])
    df['(5)毛利率'] = _div(df['(4)毛利'], df['(1)营业收入'])
    df['毛利率判断'] = df['(5)毛利率'].apply(_margin_label)

    # ---------------- 营业费用率（9.5 节） ----------------
    df['(7)税金及附加率'] = _div(df['(6)税金及附加'], df['(1)营业收入'])
    df['(9)销售费用率'] = _div(df['(8)销售费用'], df['(1)营业收入'])
    df['(11)管理费用率'] = _div(df['(10)管理费用'], df['(1)营业收入'])
    df['(13)研发费用率'] = _div(df['(12)研发费用'], df['(1)营业收入'])
    df['(16)资产减值损失率'] = _div(
        df['(14)经营资产减值损失'] + df['(15)信用减值损失'],
        df['(1)营业收入'],
    )
    df['(21)营业外收支及其他占营业收入的比例'] = _div(
        df['(17)资产处置收益'] + df['(18)其他收益']
        + df['(19)营业外收入'] - df['(20)营业外支出'],
        df['(1)营业收入'],
    )
    df['期间费用率合计'] = (
        df['(8)销售费用'] + df['(10)管理费用'] + df['(12)研发费用']
    ) / df['(1)营业收入']

    # ---------------- 利润分析（9.6 节） ----------------
    df['营业收入利润率'] = _div(df['(24)息前税后经营利润'], df['(1)营业收入'])
    df['息税前经营利润占比'] = _div(df['(22)息税前经营利润'], df['(38)息税前利润总额'])
    df['息税前金融资产收益占比'] = _div(df['(32)息税前金融资产收益'], df['(38)息税前利润总额'])
    df['长期股权投资收益占比'] = _div(df['(36)长期股权投资收益'], df['(38)息税前利润总额'])

    # ---------------- 财务成本负担率（9.7 节） ----------------
    # 财务成本负担率 = 真实财务费用 / 息税前利润总额
    df['财务成本负担率'] = _div(df['(41)真实财务费用'], df['(38)息税前利润总额'])

    # ---------------- 实际所得税税率（9.8 节） ----------------
    # (47) 已在 restructure 中计算，这里仅补一个"名义税率 25%"对比列
    df['名义所得税率'] = DEFAULT_TAX_RATE

    # ---------------- 净利润与 EVA（9.9 节） ----------------
    df['净利率'] = _div(df['(48)净利润'], df['(1)营业收入'])
    df['ROE(净资产收益率)'] = _div(df['(48)净利润'], df['平均股东权益'])
    df['EVA回报率'] = _div(df['(50)股权价值增加值'], df['平均股东权益'])
    df['价值判断'] = df['(50)股权价值增加值'].apply(_eva_label)

    # ---------------- 趋势变化 ----------------
    diff_specs = [
        ('(5)毛利率', '毛利率变化(pp)', 100.0),
        ('期间费用率合计', '期间费用率变化(pp)', 100.0),
        ('(16)资产减值损失率', '资产减值损失率变化(pp)', 100.0),
        ('净利率', '净利率变化(pp)', 100.0),
        ('营业收入同比增长率', '营收增速变化(pp)', 100.0),
    ]
    for source, target, multiplier in diff_specs:
        if source in df.columns:
            df[target] = df[source].diff(-1) * multiplier

    return df


# ============================================================================
# 4. 结论与风险提示
# ============================================================================

def _risk_flags(row, df: pd.DataFrame) -> list[str]:
    flags: list[str] = []

    margin = row['(5)毛利率']
    if pd.notna(margin) and margin < 0.15:
        flags.append(f'毛利率 {margin:.2%}，处于过度竞争行业')

    fee_rate = row['(16)资产减值损失率']
    if pd.notna(fee_rate) and fee_rate > 0.05:
        flags.append(f'资产减值损失率 {fee_rate:.2%}，关注经营资产管理与商誉减值风险')

    fin_burden = row['财务成本负担率']
    if pd.notna(fin_burden) and fin_burden > 0.50:
        flags.append(f'财务成本负担率 {fin_burden:.2%}，公司主要在为银行打工')

    eva = row['(50)股权价值增加值']
    if eva < -EPS:
        flags.append(f'股权价值增加值 {_money(eva)}，损毁股东价值')

    revenue_growth = row['营业收入同比增长率']
    gross_growth = row['(4)毛利'].pct_change() if hasattr(row['(4)毛利'], 'pct_change') else np.nan
    if pd.notna(revenue_growth) and revenue_growth > 0.05:
        # 收入增长但毛利没跟上 → 增收不增利
        prev_gross = None
        if len(df) > 1:
            prev_gross = df['(4)毛利'].iloc[df.index.get_loc(row.name) + 1] \
                if df.index.get_loc(row.name) + 1 < len(df) else None
        if prev_gross is not None and prev_gross != 0:
            gross_growth_now = (row['(4)毛利'] - prev_gross) / abs(prev_gross)
            if gross_growth_now < revenue_growth / 2:
                flags.append('营业收入增长但毛利增长明显落后，存在增收不增利')

    tax_rate = row['(47)实际所得税税率']
    if pd.notna(tax_rate) and tax_rate > 0.30:
        flags.append(f'实际所得税税率 {tax_rate:.2%}，高于法定 25%')

    return flags


def build_conclusion(analyzed: pd.DataFrame) -> pd.DataFrame:
    """生成分年度结论表。"""
    records = []
    for year, row in analyzed.iterrows():
        year_text = year.strftime('%Y-%m-%d') if hasattr(year, 'strftime') else str(year)
        records.append({
            '年度': year_text,
            '营业收入': (
                f"营业收入 {_money(row['(1)营业收入'])}"
                f"（同比 {_pct(row['营业收入同比增长率'])}，{row['营业收入类型']}）"
            ),
            '毛利与成本': (
                f"营业成本率 {_pct(row['(3)营业成本率'])}；"
                f"毛利率 {_pct(row['(5)毛利率'])}（{row['毛利率判断']}）"
            ),
            '营业费用': (
                f"税金及附加率 {_pct(row['(7)税金及附加率'])}；"
                f"销售费用率 {_pct(row['(9)销售费用率'])}；"
                f"管理费用率 {_pct(row['(11)管理费用率'])}；"
                f"研发费用率 {_pct(row['(13)研发费用率'])}；"
                f"资产减值损失率 {_pct(row['(16)资产减值损失率'])}"
            ),
            '利润与价值': (
                f"息税前经营利润 {_money(row['(22)息税前经营利润'])}；"
                f"营业收入利润率 {_pct(row['营业收入利润率'])}；"
                f"净利率 {_pct(row['净利率'])}；"
                f"ROE {_pct(row['ROE(净资产收益率)'])}"
            ),
            '财务负担': (
                f"真实财务费用 {_money(row['(41)真实财务费用'])}；"
                f"财务成本负担率 {_pct(row['财务成本负担率'])}；"
                f"实际所得税税率 {_pct(row['(47)实际所得税税率'])}"
            ),
            '风险提示': '；'.join(_risk_flags(row, analyzed)) or '未发现明显风险信号',
        })
    return pd.DataFrame(records)


# ============================================================================
# 5. Excel 输出
# ============================================================================

EVA_LINE_ORDER = [
    # 经营活动
    '(1)营业收入', '(2)营业成本', '(3)营业成本率', '(4)毛利', '(5)毛利率',
    '(6)税金及附加', '(7)税金及附加率',
    '(8)销售费用', '(9)销售费用率',
    '(10)管理费用', '(11)管理费用率',
    '(12)研发费用', '(13)研发费用率',
    '(14)经营资产减值损失', '(15)信用减值损失', '(16)资产减值损失率',
    '(17)资产处置收益', '(18)其他收益', '(19)营业外收入', '(20)营业外支出',
    '(21)营业外收支及其他占营业收入的比例',
    '(22)息税前经营利润', '(23)经营利润所得税', '(24)息前税后经营利润',
    # 金融资产收益
    '(26)短期投资收益', '(27)利息收入', '(28)净敞口套期收益',
    '(29)公允价值变动净收益', '(30)汇兑净收益', '(31)其他综合收益',
    '(32)息税前金融资产收益', '(33)金融资产收益所得税', '(34)息前税后金融资产收益',
    # 长期股权投资收益
    '(36)长期股权投资收益',
    # 利润总额
    '(38)息税前利润总额', '(39)息前税后利润总额',
    # 财务费用
    '(41)真实财务费用', '(42)财务费用抵税效应', '(43)税后真实财务费用',
    '(45)税前利润', '(46)减：所得税', '(47)实际所得税税率', '(48)净利润',
    # EVA
    '平均股东权益', '(49)股权资本成本', '股东预期回报率', '(50)股权价值增加值',
    '价值判断',
]

_LINE_CATEGORY = {
    '(1)营业收入': '经营活动', '(2)营业成本': '经营活动', '(3)营业成本率': '经营活动',
    '(4)毛利': '经营活动', '(5)毛利率': '经营活动',
    '(6)税金及附加': '经营活动', '(7)税金及附加率': '经营活动',
    '(8)销售费用': '经营活动', '(9)销售费用率': '经营活动',
    '(10)管理费用': '经营活动', '(11)管理费用率': '经营活动',
    '(12)研发费用': '经营活动', '(13)研发费用率': '经营活动',
    '(14)经营资产减值损失': '经营活动', '(15)信用减值损失': '经营活动',
    '(16)资产减值损失率': '经营活动',
    '(17)资产处置收益': '经营活动', '(18)其他收益': '经营活动',
    '(19)营业外收入': '经营活动', '(20)营业外支出': '经营活动',
    '(21)营业外收支及其他占营业收入的比例': '经营活动',
    '(22)息税前经营利润': '经营活动', '(23)经营利润所得税': '经营活动',
    '(24)息前税后经营利润': '经营活动',
    '(26)短期投资收益': '金融资产', '(27)利息收入': '金融资产',
    '(28)净敞口套期收益': '金融资产', '(29)公允价值变动净收益': '金融资产',
    '(30)汇兑净收益': '金融资产', '(31)其他综合收益': '金融资产',
    '(32)息税前金融资产收益': '金融资产', '(33)金融资产收益所得税': '金融资产',
    '(34)息前税后金融资产收益': '金融资产',
    '(36)长期股权投资收益': '长期股权投资',
    '(38)息税前利润总额': '利润', '(39)息前税后利润总额': '利润',
    '(41)真实财务费用': '财务费用', '(42)财务费用抵税效应': '财务费用',
    '(43)税后真实财务费用': '财务费用',
    '(45)税前利润': '利润', '(46)减：所得税': '利润',
    '(47)实际所得税税率': '利润', '(48)净利润': '利润',
    '平均股东权益': '股权资本', '(49)股权资本成本': '股权资本',
    '股东预期回报率': '股权资本', '(50)股权价值增加值': '股权资本',
    '价值判断': '股权资本',
}


def _line_category(name: str) -> str:
    return _LINE_CATEGORY.get(name, '')


def _is_ratio_column(name: str) -> bool:
    """判断是否为比例/倍数类列（这类列不换算为亿元）。"""
    ratio_keywords = ('率', '占比', '占', '回报', 'YoY', '同比', '变化(pp)')
    return any(k in str(name) for k in ratio_keywords)


def _scale_table(df: pd.DataFrame) -> pd.DataFrame:
    """把金额列从"元"换算为"亿元"。比例、倍数、文本列保持不变。"""
    out = df.copy()
    for col in out.columns:
        if not pd.api.types.is_numeric_dtype(out[col]):
            continue
        if not _is_ratio_column(str(col)):
            out[col] = out[col] / MONEY_SCALE
    return out


def _scale_eva_table(df: pd.DataFrame) -> pd.DataFrame:
    """股权价值增加表是"行=项目、列=年度"的方向，按行判断是否为金额行。"""
    out = df.copy()
    ratio_rows = {
        '(3)营业成本率', '(5)毛利率', '(7)税金及附加率', '(9)销售费用率',
        '(11)管理费用率', '(13)研发费用率', '(16)资产减值损失率',
        '(21)营业外收支及其他占营业收入的比例', '(47)实际所得税税率',
        '股东预期回报率',
    }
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
    if _is_ratio_column(name):
        return '0.00%'
    return '#,##0.00;[Red]-#,##0.00'


def _build_info_sheet(stock_name: str, stock_code: str, analyzed: pd.DataFrame) -> pd.DataFrame:
    years = analyzed.index
    year_text = f'{years[-1].year}~{years[0].year}' if len(years) else ''
    rows = [
        ('分析对象', f'{stock_name}（{stock_code}）'),
        ('分析年度', year_text),
        ('数据来源', 'akshare.stock_profit_sheet_by_report_em / stock_balance_sheet_by_report_em（东方财富年报数据）'),
        ('金额单位', '亿元（原始数据为元，导出时除以 1e8）'),
        ('重构公式1', '息税前经营利润 = 营业收入 - 营业成本 - 税金及附加 - 销售费用 - 管理费用 - 研发费用 - 经营资产减值损失 - 信用减值损失 + 资产处置收益 + 其他收益 + 营业外收入 - 营业外支出'),
        ('重构公式2', '息税前金融资产收益 = 短期投资收益 + 利息收入 + 净敞口套期收益 + 公允价值变动净收益 + 汇兑净收益 + 其他综合收益'),
        ('重构公式3', '息税前利润总额 = 息税前经营利润 + 息税前金融资产收益 + 长期股权投资收益'),
        ('重构公式4', '实际所得税税率 = 所得税费用 /（税前利润 - 长期股权投资收益）；长期股权投资收益已在被投资单位缴税'),
        ('重构公式5', '真实财务费用 = 标准利润表中的财务费用 + 利息收入（书中 9.7 节：利息收入应作为金融资产收益，而非抵减财务费用）'),
        ('重构公式6', '股权价值增加值 = 净利润 - 平均股东权益 × 股东预期回报率（默认 8%）'),
        ('股权资本口径', '平均股东权益 =（期初股东权益 + 期末股东权益）/2；最早年度无上年数据时用期末数'),
        ('分类口径', '依据《财务报表分析与股票估值》第1版第9章表9-1；部分项按第2版调整'),
        ('简化口径1', '东财标准利润表无"短期投资收益""汇兑净收益""其他综合收益"独立字段；本模块以"投资收益 - 对联营/合营企业投资收益"近似短期投资收益，汇兑净收益与其他综合收益按 0 处理'),
        ('简化口径2', '东财"资产减值损失"为合并口径，本表近似作为 (14)经营资产减值损失；长期股权投资、持有至到期投资等非经营资产减值损失未单独剔除'),
        ('简化口径3', '利息收入取东财利润表附注中的 FE_INTEREST_INCOME；若该字段缺失，(27)利息收入为 0，进而 (41)真实财务费用会被低估'),
        ('分析阈值1', '毛利率 ≥25% 为竞争格局较好，15%~25% 为高度竞争，<15% 为过度竞争（书中 9.4.2 节）'),
        ('分析阈值2', '财务成本负担率 = 真实财务费用 / 息税前利润总额；>50% 表明公司主要在为银行打工（书中 9.7 节）'),
        ('分析阈值3', '营业收入同比 >20% 为高速成长，5%~20% 为稳定成长，-5%~5% 为基本稳定，<-5% 为衰退（参考 9.2 节）'),
        ('价值判断', '股权价值增加值 >0 为创造价值；<0 为损毁价值；≈0 为仅达股东预期回报'),
    ]
    return pd.DataFrame(rows, columns=['项目', '说明'])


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
                if mode == 'mixed':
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
    ws.column_dimensions['A'].width = 32 if has_index else 18
    for c in range(2 if has_index else 1, n_cols + 1):
        col_name = df.columns[c - 2] if has_index else df.columns[c - 1]
        width = 16
        if any(k in str(col_name) for k in ('类型', '判断', '策略', '提示')):
            width = 30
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
        from openpyxl.utils import get_column_letter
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
        widths = [14, 32, 36, 42, 36, 36, 40]
    for idx, width in enumerate(widths[:len(df.columns)], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.sheet_view.showGridLines = False


def export_results(
    df: pd.DataFrame,
    stock_code: str,
    stock_name: str,
    output_dir: str | None = None,
    verbose: bool = True,
) -> str:
    """输出股权价值增加表 Excel。"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = output_dir or os.path.join(base_dir, 'Analysis_res_03_股权价值分析')
    os.makedirs(output_dir, exist_ok=True)

    safe_name = re.sub(r'[\\/:*?"<>|]', '_', str(stock_name))
    output_file = os.path.join(output_dir, f'{safe_name}_{stock_code}_股权价值分析.xlsx')

    # 表0：说明
    t0 = _build_info_sheet(stock_name, stock_code, df)

    # 表1：股权价值增加表（行=项目，列=年度）
    line_order = [x for x in EVA_LINE_ORDER if x in df.columns]
    t1 = df[line_order].T
    t1.insert(0, '类别', [_line_category(x) for x in line_order])
    t1.index.name = '项目'

    # 表2：营业收入与毛利分析
    t2 = pd.DataFrame(
        {
            '营业收入': df['(1)营业收入'],
            '营业收入同比增长率': df['营业收入同比增长率'],
            '营业收入类型': df['营业收入类型'],
            '营业成本': df['(2)营业成本'],
            '营业成本率': df['(3)营业成本率'],
            '毛利': df['(4)毛利'],
            '毛利率': df['(5)毛利率'],
            '毛利率判断': df['毛利率判断'],
        }
    )
    t2.index.name = '年度'

    # 表3：营业费用分析
    t3 = pd.DataFrame(
        {
            '营业收入': df['(1)营业收入'],
            '税金及附加': df['(6)税金及附加'],
            '税金及附加率': df['(7)税金及附加率'],
            '销售费用': df['(8)销售费用'],
            '销售费用率': df['(9)销售费用率'],
            '管理费用': df['(10)管理费用'],
            '管理费用率': df['(11)管理费用率'],
            '研发费用': df['(12)研发费用'],
            '研发费用率': df['(13)研发费用率'],
            '经营资产减值损失': df['(14)经营资产减值损失'],
            '信用减值损失': df['(15)信用减值损失'],
            '资产减值损失率': df['(16)资产减值损失率'],
            '营业外收支及其他占营业收入的比例': df['(21)营业外收支及其他占营业收入的比例'],
            '期间费用率合计': df['期间费用率合计'],
        }
    )
    t3.index.name = '年度'

    # 表4：利润与价值创造分析
    t4 = pd.DataFrame(
        {
            '息税前经营利润': df['(22)息税前经营利润'],
            '息前税后经营利润': df['(24)息前税后经营利润'],
            '营业收入利润率': df['营业收入利润率'],
            '息税前金融资产收益': df['(32)息税前金融资产收益'],
            '长期股权投资收益': df['(36)长期股权投资收益'],
            '息税前利润总额': df['(38)息税前利润总额'],
            '真实财务费用': df['(41)真实财务费用'],
            '财务成本负担率': df['财务成本负担率'],
            '税前利润': df['(45)税前利润'],
            '所得税费用': df['(46)减：所得税'],
            '实际所得税税率': df['(47)实际所得税税率'],
            '净利润': df['(48)净利润'],
            '净利率': df['净利率'],
            '平均股东权益': df['平均股东权益'],
            'ROE(净资产收益率)': df['ROE(净资产收益率)'],
            '股权资本成本': df['(49)股权资本成本'],
            '股权价值增加值': df['(50)股权价值增加值'],
            'EVA回报率': df['EVA回报率'],
            '价值判断': df['价值判断'],
        }
    )
    t4.index.name = '年度'

    # 表5：结论
    t5 = build_conclusion(df).set_index('年度') if len(df) else pd.DataFrame()

    # 金额统一换算为亿元
    t1 = _scale_eva_table(t1)
    t2 = _scale_table(t2)
    t3 = _scale_table(t3)
    t4 = _scale_table(t4)

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        t0.to_excel(writer, sheet_name='0_分析说明', index=False)
        t1.to_excel(writer, sheet_name='1_股权价值增加表')
        t2.to_excel(writer, sheet_name='2_营收与毛利分析')
        t3.to_excel(writer, sheet_name='3_营业费用分析')
        t4.to_excel(writer, sheet_name='4_利润与价值创造')
        t5.to_excel(writer, sheet_name='5_结论')

        _style_text_sheet(writer.sheets['0_分析说明'], t0)
        _style_sheet(writer.sheets['1_股权价值增加表'], t1, has_index=True, mode='mixed')
        _style_sheet(writer.sheets['2_营收与毛利分析'], t2, has_index=True, mode='mixed')
        _style_sheet(writer.sheets['3_营业费用分析'], t3, has_index=True, mode='mixed')
        _style_sheet(writer.sheets['4_利润与价值创造'], t4, has_index=True, mode='mixed')
        _style_text_sheet(writer.sheets['5_结论'], t5.reset_index())

    if verbose:
        print(f'[完成] 分析完成！结果已保存至:\n{output_file}')
    return output_file


# ============================================================================
# 6. 主程序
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

    print('\n【营业收入与毛利】')
    print(f"  营业收入: {_money(latest['(1)营业收入'])}"
          f"（同比 {_pct(latest['营业收入同比增长率'])}，{latest['营业收入类型']}）")
    print(f"  毛利率: {_pct(latest['(5)毛利率'])}（{latest['毛利率判断']}）")

    print('\n【营业费用】')
    print(f"  期间费用率合计: {_pct(latest['期间费用率合计'])}"
          f"（销售 {_pct(latest['(9)销售费用率'])}；"
          f"管理 {_pct(latest['(11)管理费用率'])}；"
          f"研发 {_pct(latest['(13)研发费用率'])}）")
    print(f"  资产减值损失率: {_pct(latest['(16)资产减值损失率'])}")

    print('\n【利润与价值创造】')
    print(f"  息税前经营利润: {_money(latest['(22)息税前经营利润'])}"
          f"（营业收入利润率 {_pct(latest['营业收入利润率'])}）")
    print(f"  净利润: {_money(latest['(48)净利润'])}"
          f"（净利率 {_pct(latest['净利率'])}；ROE {_pct(latest['ROE(净资产收益率)'])}）")
    print(f"  真实财务费用: {_money(latest['(41)真实财务费用'])}"
          f"（财务成本负担率 {_pct(latest['财务成本负担率'])}）")
    print(f"  实际所得税税率: {_pct(latest['(47)实际所得税税率'])}")
    print(f"  股权价值增加值: {_money(latest['(50)股权价值增加值'])}"
          f"（EVA回报率 {_pct(latest['EVA回报率'])}，{latest['价值判断']}）")

    flags = _risk_flags(latest, analyzed)
    print('\n【风险提示】')
    if flags:
        for flag in flags:
            print(f'  [警告] {flag}')
    else:
        print('  未发现明显风险信号')


def run_with_data(
    income_df: pd.DataFrame,
    equity_series: pd.Series,
    stock_code: str,
    stock_name: str,
    expected_return: float = DEFAULT_EXPECTED_RETURN,
    verbose: bool = False,
    output_dir: str | None = None,
    export: bool = True,
):
    """
    供主控模块调用的入口：跳过 fetch，直接用已拉取的利润表+权益数据完成分析与导出。

    参数
    ----
    income_df : DataFrame
        fetch_data() 返回的利润表（index=年度Timestamp, columns=中文科目）。
    equity_series : Series
        fetch_data() 返回的股东权益序列（index=年度Timestamp）。
    expected_return : float
        股东预期回报率（默认 8%）。
    verbose : bool
        是否打印控制台结论。
    output_dir : str | None
        可选的输出目录。

    返回
    ----
    analyzed : DataFrame
        analyze() 的结果。
    conclusion : DataFrame
        build_conclusion() 的分年度结论。
    excel_path : str
        Excel 输出路径。
    """
    restructured = restructure_eva_table(
        income_df, equity_series, expected_return=expected_return
    )
    analyzed = analyze(restructured)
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

    # 独立使用时交互获取股东预期回报率
    try:
        exp_input = input(f'请输入股东预期回报率（小数形式，默认 {DEFAULT_EXPECTED_RETURN}）: ').strip()
        expected_return = float(exp_input) if exp_input else DEFAULT_EXPECTED_RETURN
    except ValueError:
        print(f'[警告] 输入无效，使用默认值 {DEFAULT_EXPECTED_RETURN}')
        expected_return = DEFAULT_EXPECTED_RETURN

    try:
        income_df, equity_series, stock_name = fetch_data(stock_code, years=DEFAULT_YEARS)
        run_with_data(
            income_df, equity_series, stock_code, stock_name,
            expected_return=expected_return, verbose=True,
        )

    except Exception as exc:  # noqa: BLE001
        print(f'\n[错误] 分析过程中出现错误: {exc}')


if __name__ == '__main__':
    main()
