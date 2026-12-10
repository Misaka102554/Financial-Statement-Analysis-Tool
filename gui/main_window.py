# -*- coding: utf-8 -*-
"""主窗口框架：页面容器 + 页面切换 + 全局状态栏。"""

import os
import sys

from PySide6.QtCore import QEvent
from PySide6.QtWidgets import QMainWindow, QStackedWidget

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from gui.analysis_runner import ModulePreloadWorker  # noqa: E402
from gui.constants import (  # noqa: E402
    APP_DEFAULT_SIZE,
    APP_MIN_SIZE,
    APP_TITLE,
    modules_for,
)
from gui.pages.balance_result_page import BalanceResultPage  # noqa: E402
from gui.pages.cashflow_result_page import CashflowResultPage  # noqa: E402
from gui.pages.comprehensive_result_page import ComprehensiveResultPage  # noqa: E402
from gui.pages.home_page import HomePage  # noqa: E402
from gui.pages.overview_page import OverviewPage  # noqa: E402
from gui.pages.profit_result_page import ProfitResultPage  # noqa: E402


def _module_ready(info):
    """模块结果是否可用（存在且未报错）。"""
    return (
        isinstance(info, dict)
        and not info.get('error')
        and info.get('analyzed') is not None
    )


class MainWindow(QMainWindow):
    """
    应用主窗口。

    页面用 QStackedWidget 管理，后续结果页只需 add_page() 注册即可切换，
    不需要改动窗口本身的结构。
    """

    PAGE_HOME = 'home'
    PAGE_OVERVIEW = 'overview'
    PAGE_BALANCE_RESULT = 'balance_result'
    PAGE_PROFIT_RESULT = 'profit_result'
    PAGE_CASHFLOW_RESULT = 'cashflow_result'
    PAGE_COMPREHENSIVE_RESULT = 'comprehensive_result'

    def __init__(self, parent=None):
        super().__init__(parent)

        # 先初始化页面与会话状态：resize/show 过程中可能触发自适应回调
        self._pages = {}
        # 会话状态：结果页是否由“财务分析”页进入（决定返回按钮的目标）
        self._origin_overview = False
        # 后台补齐模块：待加载模块、整体进度、后台线程
        self._pending_modules = set()
        self._preload_progress = 0
        self._preload_worker = None
        # 后台补全对应的结果 dict（用于隔离上一轮任务的延迟信号）
        self._active_result = None

        self.setWindowTitle(APP_TITLE)
        self.resize(*APP_DEFAULT_SIZE)
        self.setMinimumSize(*APP_MIN_SIZE)

        self.stack = QStackedWidget()
        self.setCentralWidget(self.stack)

        # 首页
        self.home_page = HomePage()
        self.add_page(self.PAGE_HOME, self.home_page)
        self.home_page.analysis_requested.connect(self._on_analysis_requested)
        self.home_page.analysis_finished.connect(self._on_analysis_finished)
        self.show_page(self.PAGE_HOME)

        self.statusBar().showMessage('就绪')

    # ------------------------------------------------------------------
    # 页面管理
    # ------------------------------------------------------------------
    def add_page(self, name: str, widget):
        """注册页面并返回该页面对象。"""
        self._pages[name] = widget
        self.stack.addWidget(widget)
        return widget

    def show_page(self, name: str):
        """切换到指定页面。"""
        widget = self._pages.get(name)
        if widget is None:
            return
        self.stack.setCurrentWidget(widget)

    def current_page_name(self):
        widget = self.stack.currentWidget()
        for name, page in self._pages.items():
            if page is widget:
                return name
        return None

    # ------------------------------------------------------------------
    # 全屏 / 非全屏自适应
    # ------------------------------------------------------------------
    def changeEvent(self, event):  # noqa: N802
        super().changeEvent(event)
        if event.type() == QEvent.WindowStateChange:
            self._apply_compact_mode()

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        self._apply_compact_mode()

    def _apply_compact_mode(self):
        """非全屏（小窗口 / 半屏）时结果页切换紧凑文案。"""
        pages = getattr(self, '_pages', None)
        if not pages:
            return
        compact = not (self.isMaximized() or self.isFullScreen())
        for page in pages.values():
            if hasattr(page, 'set_compact'):
                page.set_compact(compact)

    # ------------------------------------------------------------------
    # 首页回调
    # ------------------------------------------------------------------
    def _on_analysis_requested(self, stock_code: str, module_label: str):
        """首页校验通过后的入口。"""
        self.statusBar().showMessage(
            f'正在分析：{stock_code} · {module_label}'
        )

    def _on_analysis_finished(self, result: dict, module_label: str):
        """分析完成后：按本次请求对应的模块跳转结果页并最大化显示。"""
        name = result.get('stock_name', '')
        elapsed = result.get('elapsed', 0.0)
        self.statusBar().showMessage(
            f'分析完成：{name}（耗时 {elapsed:.1f} 秒）'
        )

        # 新一轮分析：清空上一轮的会话状态
        self._origin_overview = False
        self._pending_modules = set()
        self._preload_progress = 0
        self._active_result = result
        self._preload_worker = None

        # 用“本次请求”的下拉选项推导模块计划，而不是全局状态或结果内容猜测，
        # 这样即使后台同时存在多个分析结果，也不会误跳转。
        _modules, export_modules = modules_for(module_label)

        if export_modules == [2]:
            page = self._open_result_page(
                self.PAGE_BALANCE_RESULT, BalanceResultPage, 'mod_02', result,
                maximize=True,
            )
            self._start_preload(result, page)
        elif export_modules == [3]:
            page = self._open_result_page(
                self.PAGE_PROFIT_RESULT, ProfitResultPage, 'mod_03', result,
                maximize=True,
            )
            self._start_preload(result, page)
        elif export_modules == [5]:
            page = self._open_result_page(
                self.PAGE_CASHFLOW_RESULT, CashflowResultPage, 'mod_05', result,
                maximize=True,
            )
            self._start_preload(result, page)
        elif export_modules == [4]:
            page = self._open_result_page(
                self.PAGE_COMPREHENSIVE_RESULT,
                ComprehensiveResultPage,
                'mod_04',
                result,
                maximize=True,
            )
            self._start_preload(result, page)
        elif export_modules == [2, 3, 4, 5]:
            # 概览页允许部分模块失败：只要有一个模块成功就进入概览，
            # 失败模块在卡片上标注“分析失败”，不阻断整体结果展示。
            self._open_result_page(
                self.PAGE_OVERVIEW,
                OverviewPage,
                'mod_02',
                result,
                required_keys=('mod_02', 'mod_03', 'mod_04', 'mod_05'),
                require_any=True,
                maximize=True,
            )

    def _open_result_page(self, page_name, page_class, module_key, result,
                          required_keys=None, require_any=False,
                          maximize=False, from_nav=False):
        """校验结果可用后打开对应结果页；返回页面对象（失败返回 None）。"""
        keys = required_keys or (module_key,)
        states = [_module_ready(result.get(key)) for key in keys]
        if require_any:
            if not any(states):
                return None
        elif not all(states):
            return None

        page = self._pages.get(page_name)
        if page is None:
            page = page_class()
            page.back_requested.connect(self._go_back)
            page.module_nav_requested.connect(
                lambda name, source=page: self._on_module_nav_requested(name, source)
            )
            self.add_page(page_name, page)

        page.load(result)

        if page_name == self.PAGE_OVERVIEW:
            self._origin_overview = True
        elif not from_nav:
            self._origin_overview = False

        self.show_page(page_name)
        if maximize:
            self.showMaximized()
        self._apply_back_kind(page_name)
        self._apply_pending_state(page)
        self._apply_compact_mode()
        return page

    def _apply_back_kind(self, page_name):
        """左上角按钮目标：财务分析页进入的模块返回财务分析，否则返回主界面。"""
        page = self._pages.get(page_name)
        if page is None or not hasattr(page, 'set_back_kind'):
            return
        kind = 'overview' if (
            self._origin_overview and page_name != self.PAGE_OVERVIEW
        ) else 'home'
        page.set_back_kind(kind)

    def _on_module_nav_requested(self, target_page_name: str, source_page=None):
        """结果页之间的跳转：复用发起跳转的页面自己的 result，保持窗口大小。"""
        source = source_page or self.sender()
        result = getattr(source, '_result', None)
        if result is None:
            return

        # 从财务分析页进入模块，后续返回按钮都指回财务分析页
        if source is self._pages.get(self.PAGE_OVERVIEW):
            self._origin_overview = True

        # 页面名 → (PAGE 常量, 页面类, 模块 key)
        _PAGE_MAP = {
            'PAGE_OVERVIEW': (self.PAGE_OVERVIEW, OverviewPage, 'mod_02'),
            'PAGE_BALANCE_RESULT': (self.PAGE_BALANCE_RESULT, BalanceResultPage, 'mod_02'),
            'PAGE_PROFIT_RESULT': (self.PAGE_PROFIT_RESULT, ProfitResultPage, 'mod_03'),
            'PAGE_COMPREHENSIVE_RESULT': (self.PAGE_COMPREHENSIVE_RESULT, ComprehensiveResultPage, 'mod_04'),
            'PAGE_CASHFLOW_RESULT': (self.PAGE_CASHFLOW_RESULT, CashflowResultPage, 'mod_05'),
        }
        mapping = _PAGE_MAP.get(target_page_name)
        if mapping is None:
            return
        self._open_result_page(*mapping, result, from_nav=True)

    def _go_back(self):
        """返回：财务分析进入的模块回财务分析页，其余回主界面。"""
        current = self.current_page_name()
        if self._origin_overview and current != self.PAGE_OVERVIEW:
            overview = self._pages.get(self.PAGE_OVERVIEW)
            page = self.stack.currentWidget()
            result = getattr(page, '_result', None)
            if overview is not None and result is not None:
                overview.load(result)
                self.show_page(self.PAGE_OVERVIEW)
                self._apply_back_kind(self.PAGE_OVERVIEW)
                self._apply_compact_mode()
                return

        self._origin_overview = False
        self._pending_modules = set()
        self.show_page(self.PAGE_HOME)
        self.showNormal()

    # ------------------------------------------------------------------
    # 后台补齐其余分析模块
    # ------------------------------------------------------------------
    def _start_preload(self, result, page):
        """结果页显示后，后台加载其余模块，并在按钮上显示进度。"""
        if page is None:
            return
        pending = [
            key for key in ('mod_02', 'mod_03', 'mod_04', 'mod_05')
            if not _module_ready(result.get(key))
        ]
        if not pending:
            return

        self._pending_modules = set(pending)
        self._preload_progress = 0
        self._apply_pending_state(page)

        worker = ModulePreloadWorker(
            result.get('stock_code') or result.get('stock_name', ''),
            pending,
            years=result.get('years', 5),
        )
        worker.progress.connect(lambda pct: self._on_preload_progress(result, pct))
        worker.module_ready.connect(
            lambda key, info: self._on_preload_module(result, key, info)
        )
        worker.failed_all.connect(lambda msg: self._on_preload_failed(result, msg))
        worker.finished.connect(self._on_preload_finished)
        worker.finished.connect(worker.deleteLater)
        worker.start()
        self._preload_worker = worker

    def _on_preload_finished(self):
        if self.sender() is self._preload_worker:
            self._preload_worker = None

    def _apply_pending_state(self, page):
        if page is None or not hasattr(page, 'set_pending_modules'):
            return
        if self._pending_modules:
            page.set_pending_modules(self._pending_modules)
            page.set_module_progress(self._preload_progress)

    def _pages_with_result(self, result):
        for page in self._pages.values():
            if getattr(page, '_result', None) is result:
                yield page

    def _on_preload_progress(self, result, percent):
        if result is not self._active_result:
            return
        self._preload_progress = percent
        for page in self._pages_with_result(result):
            if hasattr(page, 'set_module_progress'):
                page.set_module_progress(percent)

    def _on_preload_module(self, result, key, info):
        if isinstance(info, dict):
            result[key] = info
        for page in self._pages_with_result(result):
            if hasattr(page, 'on_module_loaded'):
                page.on_module_loaded(key)
        if result is self._active_result:
            self._pending_modules.discard(key)

    def _on_preload_failed(self, result, message):
        if result is not self._active_result:
            return
        self.statusBar().showMessage('后台补全模块失败：{0}'.format(message))
        self._pending_modules = set()
        self._preload_progress = 0
        for page in self._pages_with_result(result):
            if hasattr(page, 'clear_pending'):
                page.clear_pending()
