# -*- coding: utf-8 -*-
"""
mod_06_data_fetcher.py
======================
统一数据获取模块。

功能
----
一次性拉取 3 张 akshare 年报（资产负债表、利润表、现金流量表），
复用 mod_02 / mod_03 / mod_05 已有的清洗逻辑，返回结构化的原始数据，
供主控模块 run_all.py 分发给各分析模块。

设计原则
--------
- 各模块 fetch_data 已内置完整的"akshare 拉取 + 字段映射 + 年报过滤 +
  去重"逻辑，本模块只负责统一调度，避免重复实现清洗代码；
- 接受资产负债表被 mod_02 和 mod_03 各拉一次（akshare 接口很快），
  后续如需优化可在 akshare 调用层加缓存；
- 本模块不做任何分析与重构，只提供"fetch 并打包"服务。
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd

from mod_02_asset_capital_analysis import (
    DEFAULT_YEARS,
    fetch_data as fetch_bs,
    fetch_income_data as fetch_income_for_turnover,
)
from mod_03_equity_value_added import fetch_data as fetch_eva
from mod_05_cashflow_statement import fetch_cashflow


@dataclass
class StockRawData:
    """
    统一的原始数据容器。

    字段含义完全沿用各模块 fetch_data 的返回格式，不做二次转换。
    """
    stock_code: str
    stock_name: str
    years: int
    bs_for_mod02: pd.DataFrame          # mod_02 fetch_data 返回值 (index=科目, columns=年度Timestamp)
    income_for_turnover: pd.DataFrame   # mod_02 fetch_income_data 返回值 (index=年度Timestamp, columns=[营业收入, 营业成本])
    income_for_eva: pd.DataFrame        # mod_03 fetch_data 的 income_df (index=年度Timestamp)
    equity_series: pd.Series            # mod_03 fetch_data 的 equity_series (index=年度Timestamp)
    cashflow: pd.DataFrame              # mod_05 fetch_cashflow 返回值 (index=年度Timestamp)
    elapsed: float = 0.0                # fetch 总耗时（秒）


def fetch_all_raw(
    stock_code: str,
    years: int = DEFAULT_YEARS,
    verbose: bool = True,
) -> StockRawData:
    """
    统一拉取所有原始报表。

    参数
    ----
    stock_code : str
        带交易所前缀的代码，如 SH600900。
    years : int
        取最近多少个年报。
    verbose : bool
        是否打印进度（主控层会自己打印，所以这里传 False）。

    返回
    ----
    StockRawData
        包含所有模块所需的原始数据。
    """
    t0 = time.perf_counter()

    # --- mod_02 需要的资产负债表 + 利润表（用于周转率） ---
    if verbose:
        print('  [fetcher] 拉取资产负债表...', end=' ', flush=True)
    bs_for_mod02, stock_name_bs = fetch_bs(stock_code, years=years, verbose=False)
    income_for_turnover = fetch_income_for_turnover(stock_code, years=years)
    if verbose:
        print(f'完成 ({len(bs_for_mod02.columns)} 年)')

    # --- mod_03 需要的利润表 + 股东权益 ---
    if verbose:
        print('  [fetcher] 拉取利润表...', end=' ', flush=True)
    income_for_eva, equity_series, stock_name_eva = fetch_eva(
        stock_code, years=years, verbose=False
    )
    if verbose:
        print(f'完成 ({len(income_for_eva)} 年)')

    # --- mod_05 需要的现金流量表 ---
    if verbose:
        print('  [fetcher] 拉取现金流量表...', end=' ', flush=True)
    cashflow, stock_name_cf = fetch_cashflow(stock_code, years=years, verbose=False)
    if verbose:
        print(f'完成 ({len(cashflow)} 年)')

    # 统一股票名称（取第一个非默认值）
    stock_name = stock_name_bs or stock_name_eva or stock_name_cf or stock_code

    elapsed = time.perf_counter() - t0

    if verbose:
        print(f'  [fetcher] 原始数据全部就绪，耗时 {elapsed:.1f}s')

    return StockRawData(
        stock_code=stock_code,
        stock_name=stock_name,
        years=years,
        bs_for_mod02=bs_for_mod02,
        income_for_turnover=income_for_turnover,
        income_for_eva=income_for_eva,
        equity_series=equity_series,
        cashflow=cashflow,
        elapsed=elapsed,
    )
