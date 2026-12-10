# -*- coding: utf-8 -*-
"""
main.py
=======
主控入口：一键运行 mod_02 ~ mod_05 全部分析。

功能
----
1. 通过 mod_06_data_fetcher 一次性拉取 3 张 akshare 年报（资产负债表、利润表、现金流量表）；
2. 分发给各模块的 run_with_data 入口，跳过重复 fetch；
3. 打印精选核心结论 + 风险提示汇总（终端输出）；
4. Excel 输出保持各模块原样；
5. 返回结构化 dict，供后续 GUI 模块消费。

用法
----
    # 命令行 / 终端
    python main.py
    python main.py --stock 长江电力 --years 5 --modules 2,3,4,5

    # 代码调用
    from main import run_all
    result = run_all('长江电力', years=5)

作者说明
--------
- 各模块独立运行（python mod_02_xxx.py）的行为**完全不变**；
- 仅"主控层一次拉全数据、分发给模块"这条路径是新增的；
- 返回的 dict 结构见 run_all() 文档。
"""

from __future__ import annotations

import argparse
import os
import sys
import time

import pandas as pd

from mod_01_stock_utils import get_full_stock_code
from mod_02_asset_capital_analysis import run_with_data as mod02_run
from mod_03_equity_value_added import DEFAULT_EXPECTED_RETURN, run_with_data as mod03_run
from mod_04_comprehensive_analysis import run_with_data as mod04_run
from mod_05_cashflow_statement import DEFAULT_VAT_RATE, run_with_data as mod05_run
from mod_06_data_fetcher import fetch_all_raw


# ============================================================================
# 常量
# ============================================================================

MODULE_META = {
    2: {'label': '模块 2 资产资本表',   'key': 'mod_02'},
    3: {'label': '模块 3 股权价值增加', 'key': 'mod_03'},
    4: {'label': '模块 4 综合分析',     'key': 'mod_04'},
    5: {'label': '模块 5 现金流量',     'key': 'mod_05'},
}

# 对齐打印：输出条目左侧的统一宽度（中文按 2 字符算）
_ITEM_WIDTH = 38


# ============================================================================
# 终端工具函数
# ============================================================================

def _clickable(path: str) -> str:
    """
    生成 OSC 8 可点击链接。

    支持 Trae 内置终端 / Windows Terminal；cmd.exe 不识别时降级为纯路径。
    """
    abs_path = os.path.abspath(path).replace('\\', '/')
    display = os.path.basename(path)
    # file URI：Windows 用 file:///D:/... 格式
    link = f'\x1b]8;;file:///{abs_path}\x1b\\{display}\x1b]8;;\x1b\\'
    return link


def _money(x) -> str:
    """金额格式化：元 → 亿元，两位小数。"""
    if pd.isna(x):
        return '不适用'
    return f'{float(x) / 1e8:,.2f} 亿元'


def _pct(x) -> str:
    """百分比格式化：小数 → 百分数，两位小数。"""
    if pd.isna(x):
        return '不适用'
    return f'{float(x) * 100:.2f}%'


def _num(x) -> str:
    """普通数值格式化：两位小数。"""
    if pd.isna(x):
        return '不适用'
    return f'{float(x):.2f}'


def _align(label: str, value: str) -> str:
    """输出条目：左对齐 label 到 _ITEM_WIDTH，再拼接 value。"""
    width = sum(2 if ord(c) > 127 else 1 for c in label)
    pad = max(0, _ITEM_WIDTH - width)
    return f'{label}{" " * pad} {value}'


# ============================================================================
# 精选核心结论打印
# ============================================================================

def _print_mod02_summary(analyzed: pd.DataFrame):
    """模块 2 精选结论（7 条）。"""
    if analyzed is None or analyzed.empty:
        return
    latest = analyzed.iloc[0]
    asset_text = f'{_pct(latest["经营资产占比"])}（{latest["资产结构类型"]}）'
    print(f'  {_align("经营资产占比", asset_text)}')
    fin_text = f'{_pct(latest["金融资产占比"])}；长期股权投资占比 {_pct(latest["长期股权投资占比"])}'
    print(f'  {_align("金融资产占比", fin_text)}')
    debt_text = f'{_pct(latest["有息债务率"])}（{latest["资本结构类型"]}）'
    print(f'  {_align("有息债务率", debt_text)}')
    lever_text = f'{_num(latest["财务杠杆倍数"])} 倍（{latest["财务杠杆判断"]}）'
    print(f'  {_align("财务杠杆", lever_text)}')
    print(f'  {_align("资产资本结构", latest["资产资本结构类型"])}')
    turnover_text = _pct(latest['周转性经营投入长期化率'])
    if turnover_text == '不适用':
        turnover_val = latest['周转性经营投入长期化率判断']
    else:
        turnover_val = f'{turnover_text}（{latest["周转性经营投入长期化率判断"]}）'
    print(f'  {_align("周转性经营投入长期化率", turnover_val)}')
    diff = latest['分类差异（资产）']
    if abs(diff) > 0.01 * max(abs(latest['资产总额']), 1):
        print(f'  ⚠ 分类差异 {_money(diff)}（可能含未分类科目）')
    else:
        print(f'  {_align("分类差异", _money(diff) + "（在合理范围内）")}')


def _print_mod03_summary(analyzed: pd.DataFrame):
    """模块 3 精选结论（5 条）。"""
    if analyzed is None or analyzed.empty:
        return
    latest = analyzed.iloc[0]
    rev_text = f'{_money(latest["(1)营业收入"])}（同比 {_pct(latest["营业收入同比增长率"])}，{latest["营业收入类型"]}）'
    print(f'  {_align("营业收入", rev_text)}')
    gross_text = f'{_pct(latest["(5)毛利率"])}（{latest["毛利率判断"]}）'
    print(f'  {_align("毛利率", gross_text)}')
    profit_text = (
        f'{_money(latest["(48)净利润"])}（净利率 {_pct(latest["净利率"])}，'
        f'ROE {_pct(latest["ROE(净资产收益率)"])}）'
    )
    print(f'  {_align("净利润", profit_text)}')
    print(f'  {_align("财务成本负担率", _pct(latest["财务成本负担率"]))}')
    eva_text = (
        f'{_money(latest["(50)股权价值增加值"])}（EVA回报率 '
        f'{_pct(latest["EVA回报率"])}，{latest["价值判断"]}）'
    )
    print(f'  {_align("股权价值增加值", eva_text)}')


def _print_mod04_summary(analyzed: pd.DataFrame):
    """模块 4 精选结论（5 条）。"""
    if analyzed is None or analyzed.empty:
        return
    latest = analyzed.iloc[0]
    roic_text = f'{_pct(latest["ROIC(息前税后经营)"])}（{latest["ROIC 判断"]}）'
    print(f'  {_align("ROIC(经营)", roic_text)}')
    fin_yield = f'金融 {_pct(latest["金融资产收益率"])}；长期股权投资 {_pct(latest["长期股权投资收益率"])}'
    print(f'  {_align("资产收益率", fin_yield)}')
    print(f'  {_align("税后债务成本", _pct(latest["税后债务成本"]))}')
    roe_text = (
        f'{_pct(latest["ROE(杜邦)"])} = '
        f'经营 {_pct(latest["杜邦分解_经营贡献"])} + '
        f'金融 {_pct(latest["杜邦分解_金融贡献"])} + '
        f'投资 {_pct(latest["杜邦分解_投资贡献"])} + '
        f'债务抵减 {_pct(latest["杜邦分解_债务成本抵减"])}'
    )
    print(f'  {_align("ROE(杜邦分解)", roe_text)}')
    print(f'  {_align("价值创造类型", latest["价值创造类型"])}')


def _print_mod05_summary(analyzed: pd.DataFrame):
    """模块 5 精选结论（5 条）。"""
    if analyzed is None or analyzed.empty:
        return
    latest = analyzed.iloc[0]
    print(f'  {_align("营业收入现金含量", _num(latest["营业收入现金含量"]))}')
    print(f'  {_align("净利润现金含量", _num(latest["净利润现金含量"]))}')
    print(f'  {_align("经营现金流状态", latest["经营现金流状态"])}')
    fcf_text = f'{_money(latest["经营资产自由现金流"])}（自由现金流率 {_pct(latest["自由现金流率"])}）'
    print(f'  {_align("经营资产自由现金流", fcf_text)}')
    print(f'  {_align("分红率(近似)", _pct(latest["分红率(近似)"]))}')


def _print_excel_links(results: dict):
    """Excel 输出：文件名 + 对齐 + 可点击链接。"""
    print('──────────── Excel 输出 ────────────')
    for mod_id in (2, 3, 4, 5):
        key = f'mod_{mod_id:02d}'
        info = results.get(key)
        if info is None or info.get('excel_path') is None:
            continue
        path = info['excel_path']
        label = MODULE_META[mod_id]['label']
        label_width = sum(2 if ord(c) > 127 else 1 for c in label)
        pad = max(0, 20 - label_width)
        link = _clickable(path)
        print(f'  ✅ {label}{" " * pad} {link}')


# ============================================================================
# 风险提示汇总
# ============================================================================

def _collect_risk_flags(results: dict) -> list[tuple[int, str]]:
    """
    从各模块 analyzed DataFrame 提取风险提示。

    通过 import 各模块的 _risk_flags 内部函数获取。
    同一警告文本可能被多个模块标记，这里去重保留第一条。
    """
    flags: list[tuple[int, str]] = []

    for mod_id in (2, 3, 4, 5):
        key = f'mod_{mod_id:02d}'
        info = results.get(key)
        if info is None:
            continue
        analyzed = info.get('analyzed')
        if analyzed is None or analyzed.empty:
            continue

        try:
            if mod_id == 2:
                from mod_02_asset_capital_analysis import _risk_flags as rf
                msgs = rf(analyzed.iloc[0], analyzed)
            elif mod_id == 3:
                from mod_03_equity_value_added import _risk_flags as rf
                msgs = rf(analyzed.iloc[0], analyzed)
            elif mod_id == 4:
                from mod_04_comprehensive_analysis import _risk_flags as rf
                msgs = rf(analyzed.iloc[0])
            elif mod_id == 5:
                from mod_05_cashflow_statement import _risk_flags as rf
                msgs = rf(analyzed.iloc[0])
            else:
                msgs = []
        except Exception:  # noqa: BLE001
            msgs = []

        for m in msgs:
            flags.append((mod_id, m))

    seen = set()
    unique = []
    for mod_id, msg in flags:
        if msg in seen:
            continue
        seen.add(msg)
        unique.append((mod_id, msg))

    return unique


def _print_risk_summary(results: dict):
    """打印风险提示汇总。"""
    print('──────────── 风险提示汇总 ────────────')
    flags = _collect_risk_flags(results)
    if not flags:
        print('  未发现明显风险信号')
    else:
        for mod_id, msg in flags:
            print(f'  ⚠ [{MODULE_META[mod_id]["label"]}] {msg}')


# ============================================================================
# 主控入口
# ============================================================================

def run_all(
    stock,
    years: int = 5,
    modules=None,
    expected_return: float = DEFAULT_EXPECTED_RETURN,
    vat_rate: float = DEFAULT_VAT_RATE,
    verbose: bool = True,
    output_dir: str | None = None,
    export_modules: list[int] | None = None,
    progress_cb=None,
    stage_cb=None,
) -> dict:
    """
    一键运行 mod_02 ~ mod_05 全部分析。

    参数
    ----
    stock : str
        股票名称或代码（如 '长江电力'、'600900'、'SH600900'）。
    years : int
        取最近多少个年报，默认 5。
    modules : list[int] | None
        要运行的模块编号列表，默认 [2,3,4,5]。GUI 勾选框直接映射此参数。
    expected_return : float
        股东预期回报率，默认 0.08（8%）。
    vat_rate : float
        增值税进项税率，默认 0.13（制造业）。
    verbose : bool
        是否打印终端输出（含进度、结论、Excel 链接、风险提示）。
        GUI 内嵌调用时可设为 False，只返回 dict。
    output_dir : str | None
        导出根目录。None 表示各模块默认的 Analysis_res_XX 目录；
        传入目录时全部 Excel 写入该目录（GUI 缓存模式使用）。
    export_modules : list[int] | None
        需要写 Excel 的模块编号。None 表示与 modules 相同。
        用于只输出下游结果、但需上游模块数据作为输入的场景（如只导出模块 4）。
    progress_cb : callable | None
        模块级进度回调，签名 progress_cb(mod_id: int, info: dict)。
        每完成一个模块调用一次，info 为该模块的结果字典（可能含 error）。
        GUI 后台补齐模块时用于在按钮上显示进度。
    stage_cb : callable | None
        整体阶段进度回调，签名 stage_cb(percent: int, text: str)。
        包含数据拉取（真实进度）与模块分析两个阶段，供首页进度条使用。

    返回
    ----
    dict
        结构化结果，GUI 可直接消费：
        {
            'stock_name': '长江电力',
            'stock_code': 'SH600900',
            'years': 5,
            'elapsed': 12.3,
            'mod_02': {'analyzed': DataFrame, 'conclusion': DataFrame,
                       'excel_path': str, 'turnover_df': DataFrame|None},
            'mod_03': {..},
            'mod_04': {..},
            'mod_05': {..},
        }
    """
    if modules is None:
        modules = [2, 3, 4, 5]
    modules = sorted(set(modules))
    if export_modules is None:
        export_modules = modules
    export_modules = sorted(set(export_modules))

    t_start = time.perf_counter()

    # --- 1. 识别股票代码 ---
    stock_code = get_full_stock_code(stock)
    if not stock_code:
        raise ValueError(f'无法识别股票代码：{stock}')

    if stage_cb is not None:
        stage_cb(3, '识别股票代码')

    # --- 2. 统一拉取原始数据（按需请求，避免多余接口调用）---
    need_balance = bool({2, 3} & set(modules))
    need_income = need_balance
    need_cashflow = 5 in modules

    if verbose:
        print(f'[主控] 开始分析 {stock}（{stock_code}，最近 {years} 年）')
        print('[主控] 按需拉取 akshare 年报数据...')

    def _fetch_progress(fraction, text):
        """数据拉取阶段：3%~52% 按真实拉取/清洗进度推进。"""
        if stage_cb is not None:
            stage_cb(3 + int(49 * fraction), text)

    raw = fetch_all_raw(
        stock_code, years=years, verbose=verbose,
        need_balance=need_balance,
        need_income=need_income,
        need_cashflow=need_cashflow,
        progress_cb=_fetch_progress,
    )
    stock_name = raw.stock_name
    if stage_cb is not None:
        stage_cb(53, '数据拉取完成')

    # --- 3. 分发到各模块 ---
    results: dict = {}
    analyzed_balance = None
    analyzed_eva = None
    turnover_base = None

    # 模块阶段进度：53% → 98%，按已完成的模块数均分
    _module_total = max(len(modules), 1)
    _module_done = [0]

    def _report_module(label):
        _module_done[0] += 1
        if stage_cb is not None:
            stage_cb(53 + int(45 * _module_done[0] / _module_total), label)

    # 模块 2：资产资本表
    if 2 in modules:
        try:
            analyzed_balance, conclusion_b, excel_02, turnover_base = mod02_run(
                raw.bs_for_mod02, raw.income_for_turnover,
                stock_code, stock_name, verbose=False,
                output_dir=output_dir, export=(2 in export_modules),
            )
            results['mod_02'] = {
                'analyzed': analyzed_balance,
                'conclusion': conclusion_b,
                'excel_path': excel_02,
                'turnover_df': turnover_base,
            }
            if verbose:
                print(f'[主控] 模块 2 资产资本表      ✅')
        except Exception as exc:  # noqa: BLE001
            results['mod_02'] = {'error': str(exc)}
            if verbose:
                print(f'[主控] 模块 2 资产资本表      ❌ {exc}')
        if progress_cb is not None:
            progress_cb(2, results.get('mod_02'))
        _report_module('模块 2 资产资本表完成')

    # 模块 3：股权价值增加
    if 3 in modules:
        try:
            analyzed_eva, conclusion_e, excel_03 = mod03_run(
                raw.income_for_eva, raw.equity_series,
                stock_code, stock_name,
                expected_return=expected_return, verbose=False,
                output_dir=output_dir, export=(3 in export_modules),
            )
            results['mod_03'] = {
                'analyzed': analyzed_eva,
                'conclusion': conclusion_e,
                'excel_path': excel_03,
            }
            if verbose:
                print(f'[主控] 模块 3 股权价值增加    ✅')
        except Exception as exc:  # noqa: BLE001
            results['mod_03'] = {'error': str(exc)}
            if verbose:
                print(f'[主控] 模块 3 股权价值增加    ❌ {exc}')
        if progress_cb is not None:
            progress_cb(3, results.get('mod_03'))
        _report_module('模块 3 股权价值增加完成')

    # 模块 4：综合分析（依赖 mod_02 / mod_03 结果）
    if 4 in modules:
        if analyzed_balance is None or analyzed_eva is None:
            results['mod_04'] = {'error': 'mod_02 或 mod_03 未成功运行，跳过 mod_04'}
            if verbose:
                print(f'[主控] 模块 4 综合分析        ⏭ （依赖模块未运行）')
        else:
            from mod_04_comprehensive_analysis import compute_turnover as mod04_compute_turnover
            try:
                # 复用 mod_02 已算好的传统周转率，仅补算第10章口径的经营资产类周转率
                turnover_df = mod04_compute_turnover(
                    analyzed_balance, raw.income_for_turnover,
                    base_turnover=turnover_base,
                )
            except Exception as exc_t:  # noqa: BLE001
                results['mod_04'] = {'error': f'周转率计算失败: {exc_t}'}
                if verbose:
                    print(f'[主控] 模块 4 综合分析        ❌ 周转率失败: {exc_t}')
                turnover_df = None

            if turnover_df is not None:
                try:
                    analyzed_c, conclusion_c, excel_04 = mod04_run(
                        analyzed_balance, analyzed_eva, turnover_df,
                        stock_code, stock_name, verbose=False,
                        output_dir=output_dir, export=(4 in export_modules),
                    )
                    results['mod_04'] = {
                        'analyzed': analyzed_c,
                        'conclusion': conclusion_c,
                        'excel_path': excel_04,
                    }
                    if verbose:
                        print(f'[主控] 模块 4 综合分析        ✅')
                except Exception as exc:  # noqa: BLE001
                    results['mod_04'] = {'error': str(exc)}
                    if verbose:
                        print(f'[主控] 模块 4 综合分析        ❌ {exc}')
        if progress_cb is not None:
            progress_cb(4, results.get('mod_04'))
        _report_module('模块 4 综合分析完成')

    # 模块 5：现金流量（依赖 mod_03 结果）
    if 5 in modules:
        if analyzed_eva is None:
            results['mod_05'] = {'error': 'mod_03 未成功运行，跳过 mod_05'}
            if verbose:
                print(f'[主控] 模块 5 现金流量        ⏭ （依赖模块未运行）')
        else:
            try:
                analyzed_f, conclusion_f, excel_05 = mod05_run(
                    raw.cashflow, analyzed_eva,
                    stock_code, stock_name,
                    vat_rate=vat_rate, verbose=False,
                    output_dir=output_dir, export=(5 in export_modules),
                )
                results['mod_05'] = {
                    'analyzed': analyzed_f,
                    'conclusion': conclusion_f,
                    'excel_path': excel_05,
                }
                if verbose:
                    print(f'[主控] 模块 5 现金流量        ✅')
            except Exception as exc:  # noqa: BLE001
                results['mod_05'] = {'error': str(exc)}
                if verbose:
                    print(f'[主控] 模块 5 现金流量        ❌ {exc}')
        if progress_cb is not None:
            progress_cb(5, results.get('mod_05'))
        _report_module('模块 5 现金流量完成')

    elapsed = time.perf_counter() - t_start

    # --- 4. 终端打印精选结论 ---
    if verbose:
        print()
        if 2 in modules and 'mod_02' in results and 'error' not in results['mod_02']:
            print('──────────── 模块 2 资产资本表 ────────────')
            _print_mod02_summary(results['mod_02']['analyzed'])
        if 3 in modules and 'mod_03' in results and 'error' not in results['mod_03']:
            print()
            print('──────────── 模块 3 股权价值增加 ────────────')
            _print_mod03_summary(results['mod_03']['analyzed'])
        if 4 in modules and 'mod_04' in results and 'error' not in results['mod_04']:
            print()
            print('──────────── 模块 4 综合分析 ────────────')
            _print_mod04_summary(results['mod_04']['analyzed'])
        if 5 in modules and 'mod_05' in results and 'error' not in results['mod_05']:
            print()
            print('──────────── 模块 5 现金流量 ────────────')
            _print_mod05_summary(results['mod_05']['analyzed'])

        print()
        _print_excel_links(results)
        print()
        _print_risk_summary(results)
        print()
        print(f'[主控] 全部完成，耗时 {elapsed:.1f} 秒')

    # --- 5. 组装返回 dict ---
    if stage_cb is not None:
        stage_cb(99, '整理结果')
    return {
        'stock_name': stock_name,
        'stock_code': stock_code,
        'years': years,
        'elapsed': elapsed,
        **results,
    }


# ============================================================================
# 命令行入口
# ============================================================================

def _parse_args():
    parser = argparse.ArgumentParser(description='一键运行 mod_02 ~ mod_05 全部分析')
    parser.add_argument('--stock', type=str, default='', help='股票名称或代码（留空则交互输入）')
    parser.add_argument('--years', type=int, default=5, help='最近多少年，默认 5')
    parser.add_argument(
        '--modules',
        type=str,
        default='2,3,4,5',
        help='要运行的模块编号，逗号分隔，默认 2,3,4,5',
    )
    parser.add_argument('--return', dest='exp_return', type=float, default=DEFAULT_EXPECTED_RETURN,
                        help=f'股东预期回报率（小数），默认 {DEFAULT_EXPECTED_RETURN}')
    parser.add_argument('--vat', type=float, default=DEFAULT_VAT_RATE,
                        help=f'增值税进项税率（小数），默认 {DEFAULT_VAT_RATE}')
    return parser.parse_args()


if __name__ == '__main__':
    args = _parse_args()

    stock = args.stock.strip()
    if not stock:
        stock = input('请输入股票名称或代码: ').strip()

    mods = [int(x.strip()) for x in args.modules.split(',') if x.strip()]

    try:
        run_all(
            stock=stock,
            years=args.years,
            modules=mods,
            expected_return=args.exp_return,
            vat_rate=args.vat,
            verbose=True,
        )
    except Exception as exc:  # noqa: BLE001
        print(f'\n[主控][错误] {exc}', file=sys.stderr)
        sys.exit(1)
