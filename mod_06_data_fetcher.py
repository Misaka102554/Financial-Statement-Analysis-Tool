# -*- coding: utf-8 -*-
"""
mod_06_data_fetcher.py
======================
统一数据获取模块。

功能
----
按需拉取年报数据（资产负债表 / 利润表 / 现金流量表），同一张报表在一次运行中
只调用一次 akshare 接口，清洗逻辑复用 mod_02 / mod_03 / mod_05，
结果交给主控模块 main.run_all 分发给各分析模块。

设计原则
--------
- 只拉取本次实际需要的报表：仅分析资产负债表时，不会请求现金流量表和权益数据；
- 同一张原始报表只请求一次，多个模块共用同一份原始 DataFrame；
- 会话内加 10 分钟内存缓存，重复分析同一股票时不再走网络。
"""

from __future__ import annotations

import time
from dataclasses import dataclass
from typing import Optional, Tuple

import pandas as pd

from mod_02_asset_capital_analysis import (
    DEFAULT_YEARS,
    fetch_data as fetch_bs,
    fetch_income_data as fetch_income_for_turnover,
)
from mod_03_equity_value_added import fetch_data as fetch_eva
from mod_05_cashflow_statement import fetch_cashflow

# 会话级缓存：{(endpoint, stock_code): (拉取时间, DataFrame)}
_RAW_CACHE: dict[Tuple[str, str], Tuple[float, pd.DataFrame]] = {}
_CACHE_TTL = 600.0  # 秒


def _fetch_cached(endpoint: str, stock_code: str):
    """带 TTL 的原始报表缓存，避免同一股票重复请求网络。"""
    import akshare as ak

    key = (endpoint, stock_code)
    hit = _RAW_CACHE.get(key)
    if hit is not None and time.time() - hit[0] < _CACHE_TTL:
        return hit[1]

    if endpoint == 'balance':
        df = ak.stock_balance_sheet_by_report_em(symbol=stock_code)
    elif endpoint == 'profit':
        df = ak.stock_profit_sheet_by_report_em(symbol=stock_code)
    elif endpoint == 'cashflow':
        df = ak.stock_cash_flow_sheet_by_report_em(symbol=stock_code)
    else:  # pragma: no cover - 内部调用不会走到这里
        raise ValueError(f'未知报表类型：{endpoint}')

    _RAW_CACHE[key] = (time.time(), df)
    return df


@dataclass
class StockRawData:
    """
    统一的原始数据容器。

    字段含义完全沿用各模块 fetch_data 的返回格式，不做二次转换。
    未被请求的报表对应字段为 None。
    """
    stock_code: str
    stock_name: str
    years: int
    bs_for_mod02: Optional[pd.DataFrame]      # 资产负债表（mod_02 口径）
    income_for_turnover: Optional[pd.DataFrame]  # 营业收入/营业成本（周转率用）
    income_for_eva: Optional[pd.DataFrame]    # 利润表（mod_03 口径）
    equity_series: Optional[pd.Series]        # 所有者权益（mod_03 口径）
    cashflow: Optional[pd.DataFrame]          # 现金流量表（mod_05 口径）
    elapsed: float = 0.0                      # fetch 总耗时（秒）
    requests: int = 0                         # 实际请求 akshare 的次数


def fetch_all_raw(
    stock_code: str,
    years: int = DEFAULT_YEARS,
    verbose: bool = True,
    need_balance: bool = True,
    need_income: bool = True,
    need_cashflow: bool = True,
    progress_cb=None,
) -> StockRawData:
    """
    按需拉取原始报表。

    参数
    ----
    stock_code : str
        带交易所前缀的代码，如 SH600900。
    years : int
        取最近多少个年报。
    verbose : bool
        是否打印进度（主控层会自己打印，所以这里传 False）。
    need_balance : bool
        是否需要资产负债表（模块 2 / 3 需要）。
    need_income : bool
        是否需要利润表（模块 2 周转率 / 模块 3 需要）。
    need_cashflow : bool
        是否需要现金流量表（模块 5 需要）。
    progress_cb : callable | None
        数据获取进度回调，签名 progress_cb(fraction: float, text: str)，
        fraction 取值 0~1，供 GUI 进度条展示真实拉取/清洗进度。

    返回
    ----
    StockRawData
        包含所需模块的原始数据；未请求的字段为 None。
    """
    t0 = time.perf_counter()

    def _report(fraction, text):
        """向调用方汇报数据获取进度（0~1）。"""
        if progress_cb is not None:
            progress_cb(max(0.0, min(1.0, fraction)), text)

    bs_raw = profit_raw = None
    bs_for_mod02 = income_for_turnover = None
    income_for_eva = equity_series = None
    cashflow = None
    stock_names = []
    requests = 0

    if need_balance:
        _report(0.05, '拉取资产负债表')
        bs_raw = _fetch_cached('balance', stock_code)
        requests += 1
    if need_income:
        _report(0.10, '拉取利润表')
        profit_raw = _fetch_cached('profit', stock_code)
        requests += 1

    # --- mod_02：资产负债表 + 周转率用的利润表 ---
    if need_balance:
        if verbose:
            print('  [fetcher] 清洗资产负债表...', end=' ', flush=True)
        bs_for_mod02, name_bs = fetch_bs(
            stock_code, years=years, verbose=False, raw_df=bs_raw
        )
        stock_names.append(name_bs)
        _report(0.40, '资产负债表就绪')
        if verbose:
            print(f'完成 ({len(bs_for_mod02.columns)} 年)')

    if need_income:
        income_for_turnover = fetch_income_for_turnover(
            stock_code, years=years, raw_df=profit_raw
        )
        _report(0.55, '利润表就绪')

    # --- mod_03：利润表 + 股东权益（复用同一份原始报表）---
    if need_balance and need_income:
        income_for_eva, equity_series, name_eva = fetch_eva(
            stock_code, years=years, verbose=False,
            income_raw=profit_raw, bs_raw=bs_raw,
        )
        stock_names.append(name_eva)
        _report(0.75, '股东权益数据就绪')

    # --- mod_05：现金流量表 ---
    if need_cashflow:
        if verbose:
            print('  [fetcher] 拉取现金流量表...', end=' ', flush=True)
        _report(0.80, '拉取现金流量表')
        cashflow, name_cf = fetch_cashflow(stock_code, years=years, verbose=False)
        requests += 1
        stock_names.append(name_cf)
        _report(0.98, '现金流量表就绪')
        if verbose:
            print(f'完成 ({len(cashflow)} 年)')

    stock_name = next((n for n in stock_names if n and n != stock_code), stock_code)
    elapsed = time.perf_counter() - t0
    _report(1.0, '原始数据就绪')

    if verbose:
        print(f'  [fetcher] 原始数据就绪（{requests} 次接口请求），耗时 {elapsed:.1f}s')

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
        requests=requests,
    )
