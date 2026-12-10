# -*- coding: utf-8 -*-
"""分析执行器：后台线程调用主控函数，并管理“不保存数据”时的缓存目录。"""

import atexit
import shutil
import tempfile

from PySide6.QtCore import QThread, Signal

# 本次会话创建的缓存目录，程序退出时统一清除
_CACHE_DIRS = []


def ensure_cache_dir() -> str:
    """创建一个会话级缓存目录（不保存数据时使用）。"""
    path = tempfile.mkdtemp(prefix='misaka_cache_')
    _CACHE_DIRS.append(path)
    return path


def cleanup_cache():
    """清除全部缓存目录。"""
    while _CACHE_DIRS:
        path = _CACHE_DIRS.pop()
        shutil.rmtree(path, ignore_errors=True)


atexit.register(cleanup_cache)


class AnalysisWorker(QThread):
    """在后台线程执行 main.run_all，避免阻塞界面。"""

    succeeded = Signal(dict)
    failed = Signal(str)
    # 真实进度：(百分比, 阶段说明)
    progress = Signal(int, str)

    def __init__(self, stock, modules, export_modules, output_dir=None,
                 years=5, parent=None):
        super().__init__(parent)
        self.stock = stock
        self.modules = list(modules)
        self.export_modules = list(export_modules)
        self.output_dir = output_dir
        self.years = years

    def run(self):
        try:
            from main import run_all

            result = run_all(
                self.stock,
                years=self.years,
                modules=self.modules,
                export_modules=self.export_modules,
                output_dir=self.output_dir,
                verbose=False,
                stage_cb=self.progress.emit,
            )
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(str(exc))
            return

        # 目标模块执行失败时：仅当全部目标模块都失败才按失败处理。
        # 部分模块失败仍进入结果页，概览页会把失败模块标注为“分析失败”。
        errors = []
        ok_count = 0
        for mod in self.export_modules:
            info = result.get('mod_%02d' % mod) or {}
            if isinstance(info, dict) and info.get('error'):
                errors.append(str(info['error']))
            else:
                ok_count += 1
        if errors and ok_count == 0:
            self.failed.emit('；'.join(errors))
            return

        self.succeeded.emit(result)


class ModulePreloadWorker(QThread):
    """
    结果页显示后，后台补齐其余分析模块。

    仅分析、不导出 Excel；单个模块完成即通知界面启用对应按钮并显示进度。
    """

    progress = Signal(int)          # 0~100，待加载模块的整体完成百分比
    module_ready = Signal(str, object)   # ('mod_03', info dict)
    failed_all = Signal(str)

    def __init__(self, stock, pending_keys, years=5, parent=None):
        super().__init__(parent)
        self.stock = stock
        self.pending_keys = list(pending_keys)
        self.years = years

    def run(self):
        try:
            from main import run_all

            pending = set(self.pending_keys)
            total = len(pending)
            done = [0]

            def _on_module(mod_id, info):
                key = 'mod_%02d' % mod_id
                if key not in pending:
                    return
                done[0] += 1
                self.progress.emit(int(done[0] * 100 / total))
                self.module_ready.emit(key, info)

            run_all(
                self.stock,
                years=self.years,
                modules=[2, 3, 4, 5],
                export_modules=[],
                verbose=False,
                progress_cb=_on_module,
            )
        except Exception as exc:  # noqa: BLE001
            self.failed_all.emit(str(exc))
