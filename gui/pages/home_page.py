# -*- coding: utf-8 -*-
"""主页面：股票输入 + 分析内容选择 + 一键分析（按钮与进度条同位置切换）。"""

import os
import sys

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

# 保证可以直接以模块方式导入项目根目录下的 mod_01
_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from mod_01_stock_utils import get_full_stock_code  # noqa: E402

from gui.analysis_runner import AnalysisWorker, ensure_cache_dir  # noqa: E402
from gui.constants import (  # noqa: E402
    ANALYSIS_OPTIONS,
    APP_TITLE,
    FOOTER_TEXT,
    INPUT_PLACEHOLDER,
    INVALID_STOCK_TIP,
    MODULE_PLACEHOLDER,
    NO_MODULE_TIP,
    SAVE_OPTION_TEXT,
    modules_for,
)
from gui.widgets.circular_progress import CircularProgress  # noqa: E402


class HomePage(QWidget):
    """首页：用户输入股票名称/代码并选择分析内容。"""

    # 校验通过并开始分析后发出：标准代码、下拉选项显示名
    analysis_requested = Signal(str, str)
    # 分析完成后发出：main.run_all 返回的结构化结果 + 本次请求的分析内容
    analysis_finished = Signal(dict, str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None
        self._progress_value = 0
        self._pending_label = ''

        self._build_ui()

    # ------------------------------------------------------------------
    # 界面搭建
    # ------------------------------------------------------------------
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(64, 48, 64, 32)
        root.setSpacing(0)

        # 标题
        title = QLabel(APP_TITLE)
        title.setObjectName('PageTitle')
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        root.addWidget(title)

        # 上下留白，使操作区在标题与选项之间垂直居中
        root.addStretch(1)

        # 操作区：整体限宽居中
        content_wrap = QHBoxLayout()
        content_wrap.addStretch(1)

        content_box = QWidget()
        content_box.setMinimumWidth(520)
        content_box.setMaximumWidth(760)
        content_col = QVBoxLayout(content_box)
        content_col.setContentsMargins(0, 0, 0, 0)
        content_col.setSpacing(20)

        # 输入区：股票输入 + 分析内容下拉
        form_row = QHBoxLayout()
        form_row.setSpacing(18)

        self.input_edit = QLineEdit()
        self.input_edit.setPlaceholderText(INPUT_PLACEHOLDER)
        self.input_edit.setMinimumHeight(44)
        self.input_edit.returnPressed.connect(self._on_start_clicked)
        form_row.addWidget(self.input_edit, 3)

        self.module_combo = QComboBox()
        self.module_combo.setMinimumHeight(44)
        for name, _mods, _exp in ANALYSIS_OPTIONS:
            self.module_combo.addItem(name, name)
        # 占位提示只显示在下拉框内，不作为可选项出现在列表中
        self.module_combo.setPlaceholderText(MODULE_PLACEHOLDER)
        self.module_combo.setCurrentIndex(-1)
        form_row.addWidget(self.module_combo, 2)

        content_col.addLayout(form_row)

        # 开始分析按钮 / 旋转式进度条：同一位置切换显示
        self.action_stack = QStackedWidget()
        self.action_stack.setObjectName('ActionStack')
        self.action_stack.setFixedHeight(44)

        self.start_btn = QPushButton('开始分析')
        self.start_btn.setObjectName('PrimaryButton')
        self.start_btn.setMinimumWidth(150)
        self.start_btn.setCursor(Qt.PointingHandCursor)
        self.start_btn.clicked.connect(self._on_start_clicked)
        self.action_stack.addWidget(self._wrap_center(self.start_btn))

        self.progress = CircularProgress(diameter=42, thickness=4)
        self.action_stack.addWidget(self._wrap_center(self.progress))

        content_col.addWidget(self.action_stack)

        # 完成提示
        self.status_label = QLabel('')
        self.status_label.setObjectName('StatusLabel')
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_label.setTextFormat(Qt.TextFormat.RichText)
        self.status_label.setVisible(False)
        content_col.addWidget(self.status_label)

        content_wrap.addWidget(content_box)
        content_wrap.addStretch(1)
        root.addLayout(content_wrap)

        root.addStretch(1)

        # 是否保存数据
        save_row = QHBoxLayout()
        save_row.addStretch(1)
        self.save_checkbox = QCheckBox(SAVE_OPTION_TEXT)
        self.save_checkbox.setChecked(True)
        self.save_checkbox.setCursor(Qt.PointingHandCursor)
        save_row.addWidget(self.save_checkbox)
        save_row.addStretch(1)
        root.addLayout(save_row)

        root.addSpacing(10)

        # 页脚
        footer = QLabel(FOOTER_TEXT)
        footer.setObjectName('FooterLabel')
        footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
        root.addWidget(footer)

    @staticmethod
    def _wrap_center(widget):
        """把控件放进单行布局并水平居中。"""
        holder = QWidget()
        row = QHBoxLayout(holder)
        row.setContentsMargins(0, 0, 0, 0)
        row.addStretch(1)
        row.addWidget(widget)
        row.addStretch(1)
        return holder

    # ------------------------------------------------------------------
    # 交互
    # ------------------------------------------------------------------
    def _on_start_clicked(self):
        if self._worker is not None:
            return

        text = self.input_edit.text().strip()
        module_label = self.module_combo.currentData()

        # 1. 输入为空
        if not text:
            self._warn(INVALID_STOCK_TIP)
            self.input_edit.setFocus()
            return

        # 2. 未选择分析内容
        if module_label is None:
            self._warn(NO_MODULE_TIP)
            return

        # 3. 名称/代码解析（verbose=False，避免向控制台输出日志）
        stock_code = get_full_stock_code(text, verbose=False)
        if not stock_code:
            self._warn(INVALID_STOCK_TIP)
            self.input_edit.selectAll()
            self.input_edit.setFocus()
            return

        modules, export_modules = modules_for(module_label)
        # 不勾选“是否保存数据”时，Excel 写入临时缓存目录，程序退出即清除
        output_dir = None if self.save_checkbox.isChecked() else ensure_cache_dir()

        # 记录本次请求对应的分析内容，随结果一起回传，避免依赖全局状态
        self._pending_label = module_label

        self._enter_running()
        self.analysis_requested.emit(stock_code, module_label)

        self._worker = AnalysisWorker(
            stock_code, modules, export_modules, output_dir,
            years=5, parent=self,
        )
        self._worker.succeeded.connect(self._on_analysis_succeeded)
        self._worker.failed.connect(self._on_analysis_failed)
        self._worker.progress.connect(self._on_worker_progress)
        self._worker.finished.connect(self._worker.deleteLater)
        self._worker.start()

    def _enter_running(self):
        """隐藏按钮，同一位置显示进度条，并禁用输入。"""
        self.status_label.setText('正在获取数据…')
        self.status_label.setVisible(True)
        self._progress_value = 0
        self.progress.set_value(0)
        self.action_stack.setCurrentIndex(1)
        self.input_edit.setEnabled(False)
        self.module_combo.setEnabled(False)
        self.save_checkbox.setEnabled(False)

    def _on_worker_progress(self, percent, text):
        """后台回传的真实进度（数据拉取 + 模块分析）。"""
        self._progress_value = max(self._progress_value, min(99, int(percent)))
        self.progress.set_value(self._progress_value)
        if text:
            self.status_label.setText(text)

    def _finish_running(self):
        self.status_label.setVisible(False)
        self.action_stack.setCurrentIndex(0)
        self.input_edit.setEnabled(True)
        self.module_combo.setEnabled(True)
        self.save_checkbox.setEnabled(True)
        self._worker = None

    def _on_analysis_succeeded(self, result: dict):
        self.progress.set_value(100)
        QTimer.singleShot(200, self._after_success)
        self.analysis_finished.emit(result, self._pending_label)

    def _after_success(self):
        self._finish_running()
        self.status_label.setText(
            '分析完成 <span style="color:#22C55E; font-weight:600;">√</span>'
        )
        self.status_label.setVisible(True)

    def _on_analysis_failed(self, message: str):
        self._finish_running()
        self._warn('分析失败：{0}'.format(message))

    def _warn(self, message: str):
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle('提示')
        box.setText(message)
        box.setStandardButtons(QMessageBox.StandardButton.Ok)
        box.button(QMessageBox.StandardButton.Ok).setText('确定')
        box.exec()
