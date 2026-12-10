# -*- coding: utf-8 -*-
"""综合分析概览页（主函数 output）：风险汇总 + 核心 KPI + 四个模块入口。"""

import os
import sys

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from gui.pages.result_common import (  # noqa: E402
    RISK_OK_BG,
    RISK_OK_TEXT,
    RISK_WARN_BG,
    RISK_WARN_TEXT,
    ResultHeaderMixin,
)


def _has_module(result, key):
    info = result.get(key)
    return (
        isinstance(info, dict)
        and not info.get('error')
        and info.get('analyzed') is not None
    )


class _ModuleCard(QFrame):
    """可点击的模块入口卡片。"""

    clicked = Signal(str)

    def __init__(self, title, page_name, parent=None):
        super().__init__(parent)
        self.setObjectName('ModuleCard')
        self.setAttribute(Qt.WA_Hover, True)
        self.setCursor(Qt.PointingHandCursor)
        self._page_name = page_name
        self._enabled = False

        column = QVBoxLayout(self)
        column.setContentsMargins(16, 14, 16, 14)
        column.setSpacing(6)

        head = QHBoxLayout()
        head.setContentsMargins(0, 0, 0, 0)
        head.setSpacing(8)
        self.title_label = QLabel(title)
        self.title_label.setObjectName('ModuleTitle')
        head.addWidget(self.title_label)
        head.addStretch(1)
        self.badge_label = QLabel('')
        self.badge_label.setObjectName('HintLabel')
        head.addWidget(self.badge_label)
        column.addLayout(head)

        self.summary_label = QLabel('')
        self.summary_label.setObjectName('ModuleText')
        self.summary_label.setWordWrap(True)
        column.addWidget(self.summary_label)
        column.addStretch(1)

        self.hint_label = QLabel('')
        self.hint_label.setObjectName('HintLabel')
        column.addWidget(self.hint_label)

    def set_state(self, enabled, summary, badget_text='', badge_color=None):
        self._enabled = enabled
        self.summary_label.setText(summary)
        self.badge_label.setText(badget_text)
        if badge_color:
            self.badge_label.setStyleSheet('color: {0};'.format(badge_color))
        else:
            self.badge_label.setStyleSheet('')
        self.hint_label.setText('查看详情 ›' if enabled else '本次未分析')
        self.setCursor(Qt.PointingHandCursor if enabled else Qt.ArrowCursor)

    def mouseReleaseEvent(self, event):  # noqa: N802
        if self._enabled and event.button() == Qt.LeftButton:
            if self.rect().contains(event.position().toPoint()):
                self.clicked.emit(self._page_name)
        super().mouseReleaseEvent(event)


class OverviewPage(ResultHeaderMixin, QWidget):
    """主函数（模块 2~5）结果概览。"""

    back_requested = Signal()
    module_nav_requested = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._result = None
        self._excel_dir = None
        self._build_ui()

    # ------------------------------------------------------------------
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(26, 18, 26, 18)
        root.setSpacing(14)

        # 第一行：返回 + 右侧打开目录 / 年份区间（财务分析页不提供模块跳转按钮）
        top_row = QHBoxLayout()
        top_row.setSpacing(14)

        self.back_btn = QPushButton('← 返回主界面')
        self.back_btn.setObjectName('HomeButton')
        self.back_btn.setCursor(Qt.PointingHandCursor)
        self.back_btn.clicked.connect(self.back_requested.emit)
        top_row.addWidget(self.back_btn)
        top_row.addStretch(1)

        self.open_btn = QPushButton('📂 打开输出目录')
        self.open_btn.setObjectName('GhostButton')
        self.open_btn.setCursor(Qt.PointingHandCursor)
        self.open_btn.clicked.connect(self._on_open_dir)
        top_row.addWidget(self.open_btn)

        self.subtitle_label = QLabel('')
        self.subtitle_label.setObjectName('HintLabel')
        top_row.addWidget(self.subtitle_label)

        root.addLayout(top_row)

        # 第二行：标题居中
        self.title_label = QLabel('')
        self.title_label.setObjectName('ResultTitle')
        self.title_label.setAlignment(Qt.AlignCenter)
        root.addWidget(self.title_label)

        self._init_header({}, open_text='📂 打开输出目录')

        # 风险汇总
        self.risk_card = QFrame()
        self.risk_card.setObjectName('Card')
        risk_col = QVBoxLayout(self.risk_card)
        risk_col.setContentsMargins(16, 12, 16, 12)
        risk_col.setSpacing(6)
        self.risk_title = QLabel('')
        self.risk_title.setObjectName('CardTitle')
        risk_col.addWidget(self.risk_title)

        # 按分析类别分栏展示，每栏一个模块，无风险模块不建栏
        self.risk_body = QWidget()
        self.risk_body_layout = QHBoxLayout(self.risk_body)
        self.risk_body_layout.setContentsMargins(0, 0, 0, 0)
        self.risk_body_layout.setSpacing(18)
        risk_col.addWidget(self.risk_body)
        self._risk_columns = []
        root.addWidget(self.risk_card)

        # KPI 卡片行
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(14)
        self.kpi_cards = []
        for title in (
            '营业收入', '净利润', 'ROE',
            'ROIC(经营)', '经营现金流净额', '股权价值增加值',
        ):
            card, value_label, hint_label = self._make_kpi_card(title)
            self.kpi_cards.append((value_label, hint_label))
            kpi_row.addWidget(card, 1)
        root.addLayout(kpi_row)

        # 模块入口
        module_title = QLabel('模块详情')
        module_title.setObjectName('CardTitle')
        root.addWidget(module_title)

        module_row = QHBoxLayout()
        module_row.setSpacing(14)
        specs = [
            ('资产资本', 'PAGE_BALANCE_RESULT'),
            ('利润表', 'PAGE_PROFIT_RESULT'),
            ('综合分析', 'PAGE_COMPREHENSIVE_RESULT'),
            ('现金流量', 'PAGE_CASHFLOW_RESULT'),
        ]
        self.module_cards = {}
        for title, page_name in specs:
            card = _ModuleCard(title, page_name)
            card.clicked.connect(self.module_nav_requested.emit)
            self.module_cards[page_name] = card
            module_row.addWidget(card, 1)
        root.addLayout(module_row)
        root.addStretch(1)

    @staticmethod
    def _make_kpi_card(title):
        card = QFrame()
        card.setObjectName('KpiCard')
        column = QVBoxLayout(card)
        column.setContentsMargins(16, 12, 16, 12)
        column.setSpacing(2)

        title_label = QLabel(title)
        title_label.setObjectName('KpiTitle')
        column.addWidget(title_label)

        value_label = QLabel('—')
        value_label.setObjectName('KpiValue')
        column.addWidget(value_label)

        hint_label = QLabel('')
        hint_label.setObjectName('KpiHint')
        column.addWidget(hint_label)
        return card, value_label, hint_label

    # ------------------------------------------------------------------
    # 数据填充
    # ------------------------------------------------------------------
    def load(self, result: dict):
        self._result = result
        stock_name = result.get('stock_name', '')
        stock_code = result.get('stock_code', '')

        self.title_label.setText('{0}（{1}）财务分析'.format(stock_name, stock_code))
        subtitle_full, subtitle_short = self._subtitle(result)
        self.set_page_subtitle(subtitle_full, subtitle_short)
        self._update_open_button(result)
        self._fill_risk(result)
        self._fill_kpi(result)
        self._fill_modules(result)

    @staticmethod
    def _subtitle(result):
        """返回 (完整区间文案, 紧凑区间文案)。"""
        analyzed = None
        for key in ('mod_02', 'mod_03', 'mod_04', 'mod_05'):
            info = result.get(key) or {}
            if info.get('analyzed') is not None:
                analyzed = info['analyzed']
                break
        if analyzed is None or len(analyzed.index) == 0:
            return '', ''
        years = [ts.year for ts in analyzed.index]
        return (
            '最新年度 {0} 年 · 分析区间 {1}~{2}'.format(
                years[0], min(years), max(years)
            ),
            '{0}~{1}'.format(min(years), max(years)),
        )

    def _update_open_button(self, result):
        paths = [
            (result.get(key) or {}).get('excel_path')
            for key in ('mod_02', 'mod_03', 'mod_04', 'mod_05')
        ]
        paths = [p for p in paths if p and os.path.exists(p)]
        self._excel_dir = os.path.dirname(paths[0]) if paths else None
        self.open_btn.setEnabled(bool(self._excel_dir))
        self.open_btn.setToolTip(
            '输出目录：{0}'.format(self._excel_dir) if self._excel_dir else '本次未导出 Excel'
        )

    def _collect_risks(self, result):
        """按模块收集风险提示，返回 [(模块名, [flags])]。"""
        rows = []

        if _has_module(result, 'mod_02'):
            try:
                from mod_02_asset_capital_analysis import _risk_flags
                analyzed = result['mod_02']['analyzed']
                rows.append(('资产资本', _risk_flags(analyzed.iloc[0], analyzed)))
            except Exception:  # noqa: BLE001 - 概览页不应因单模块异常整体失败
                rows.append(('资产资本', []))
        if _has_module(result, 'mod_03'):
            try:
                from mod_03_equity_value_added import _risk_flags
                analyzed = result['mod_03']['analyzed']
                rows.append(('利润表', _risk_flags(analyzed.iloc[0], analyzed)))
            except Exception:  # noqa: BLE001
                rows.append(('利润表', []))
        if _has_module(result, 'mod_04'):
            try:
                from mod_04_comprehensive_analysis import _risk_flags
                analyzed = result['mod_04']['analyzed']
                rows.append(('综合分析', _risk_flags(analyzed.iloc[0])))
            except Exception:  # noqa: BLE001
                rows.append(('综合分析', []))
        if _has_module(result, 'mod_05'):
            try:
                from mod_05_cashflow_statement import _risk_flags
                analyzed = result['mod_05']['analyzed']
                rows.append(('现金流量', _risk_flags(analyzed.iloc[0])))
            except Exception:  # noqa: BLE001
                rows.append(('现金流量', []))
        return rows

    def _fill_risk(self, result):
        rows = self._collect_risks(result)
        total = sum(len(flags) for _label, flags in rows)
        is_ok = total == 0

        bg = RISK_OK_BG if is_ok else RISK_WARN_BG
        fg = RISK_OK_TEXT if is_ok else RISK_WARN_TEXT
        self.risk_card.setStyleSheet(
            'QFrame#Card {{ background: {0}; border: 1px solid {0}; '
            'border-radius: 12px; }}'.format(bg)
        )
        self.risk_title.setStyleSheet('color: {0};'.format(fg))

        # 清空上一轮分栏
        for column in self._risk_columns:
            column.setParent(None)
            column.deleteLater()
        self._risk_columns = []

        if is_ok:
            self.risk_title.setText('未发现明显风险信号')
            message = QLabel('各模块风险检查均通过。')
            message.setObjectName('ModuleText')
            message.setStyleSheet('color: {0};'.format(fg))
            self._risk_columns.append(message)
            self.risk_body_layout.addWidget(message)
            return

        # 总条数 + 按分析类别分栏（利润表 / 综合分析 / 现金流量…），无风险不显示该栏
        self.risk_title.setText('共 {0} 项风险信号'.format(total))
        for label, flags in rows:
            if not flags:
                continue
            column = self._make_risk_column(label, flags, fg)
            self._risk_columns.append(column)
            self.risk_body_layout.addWidget(column, 1)

    @staticmethod
    def _make_risk_column(label, flags, color):
        """单个分析类别的风险栏：类别标题 + 逐条风险。"""
        column = QWidget()
        layout = QVBoxLayout(column)
        layout.setContentsMargins(0, 0, 12, 0)
        layout.setSpacing(4)

        head = QLabel('[{0}]'.format(label))
        head.setStyleSheet(
            'color: {0}; font-weight: 600;'.format(color)
        )
        layout.addWidget(head)

        for flag in flags:
            item = QLabel('• {0}'.format(flag))
            item.setWordWrap(True)
            item.setStyleSheet('color: {0};'.format(color))
            layout.addWidget(item)
        layout.addStretch(1)
        return column

    def _fill_kpi(self, result):
        labels = self.kpi_cards
        for value_label, hint_label in labels:
            value_label.setText('—')
            hint_label.setText('本次未分析')

        if _has_module(result, 'mod_03'):
            from mod_03_equity_value_added import _money, _pct
            latest = result['mod_03']['analyzed'].iloc[0]
            labels[0][0].setText(_money(latest['(1)营业收入']))
            labels[0][1].setText(
                '同比 {0} · {1}'.format(
                    _pct(latest['营业收入同比增长率']), latest['营业收入类型']
                )
            )
            labels[1][0].setText(_money(latest['(48)净利润']))
            labels[1][1].setText(
                '净利率 {0} · 毛利率 {1}'.format(
                    _pct(latest['净利率']), _pct(latest['(5)毛利率'])
                )
            )
            labels[2][0].setText(_pct(latest['ROE(净资产收益率)']))
            labels[2][1].setText('股东回报率')
            labels[5][0].setText(_money(latest['(50)股权价值增加值']))
            labels[5][1].setText(
                'EVA 回报率 {0} · {1}'.format(
                    _pct(latest['EVA回报率']), latest['价值判断']
                )
            )

        if _has_module(result, 'mod_04'):
            from mod_04_comprehensive_analysis import _pct as _pct4
            latest = result['mod_04']['analyzed'].iloc[0]
            labels[3][0].setText(_pct4(latest['ROIC(息前税后经营)']))
            labels[3][1].setText(latest['ROIC 判断'])

        if _has_module(result, 'mod_05'):
            from mod_05_cashflow_statement import _money as _money5
            from mod_05_cashflow_statement import _num_text
            latest = result['mod_05']['analyzed'].iloc[0]
            labels[4][0].setText(
                _money5(latest['(10)经营活动产生的现金流量净额'])
            )
            labels[4][1].setText(
                '净利润现金含量 {0}'.format(_num_text(latest['净利润现金含量']))
            )

    def _fill_modules(self, result):
        specs = {
            'PAGE_BALANCE_RESULT': ('mod_02', self._summary_balance),
            'PAGE_PROFIT_RESULT': ('mod_03', self._summary_profit),
            'PAGE_COMPREHENSIVE_RESULT': ('mod_04', self._summary_comprehensive),
            'PAGE_CASHFLOW_RESULT': ('mod_05', self._summary_cashflow),
        }
        risk_rows = dict(self._collect_risks(result))

        for page_name, (module_key, summarizer) in specs.items():
            card = self.module_cards[page_name]
            if not _has_module(result, module_key):
                info = result.get(module_key) or {}
                reason = '该模块分析失败' if info.get('error') else '本次未运行该模块'
                card.set_state(False, reason)
                continue

            try:
                summary = summarizer(result[module_key]['analyzed'])
            except Exception:  # noqa: BLE001
                summary = '结论摘要生成失败，可进入详情页查看'

            label = {
                'PAGE_BALANCE_RESULT': '资产资本',
                'PAGE_PROFIT_RESULT': '利润表',
                'PAGE_COMPREHENSIVE_RESULT': '综合分析',
                'PAGE_CASHFLOW_RESULT': '现金流量',
            }[page_name]
            flags = risk_rows.get(label, [])
            if flags:
                card.set_state(
                    True, summary,
                    '{0} 项风险'.format(len(flags)), RISK_WARN_TEXT,
                )
            else:
                card.set_state(True, summary, '无风险', RISK_OK_TEXT)

    @staticmethod
    def _summary_balance(analyzed):
        from mod_02_asset_capital_analysis import _pct
        latest = analyzed.iloc[0]
        return '资产资本结构：{0} · 有息债务率 {1}'.format(
            latest['资产资本结构类型'], _pct(latest['有息债务率'])
        )

    @staticmethod
    def _summary_profit(analyzed):
        from mod_03_equity_value_added import _pct
        latest = analyzed.iloc[0]
        return '毛利率 {0} · 净利率 {1} · {2}'.format(
            _pct(latest['(5)毛利率']),
            _pct(latest['净利率']),
            latest['价值判断'],
        )

    @staticmethod
    def _summary_comprehensive(analyzed):
        from mod_04_comprehensive_analysis import _pct
        latest = analyzed.iloc[0]
        return 'ROIC {0} · {1}'.format(
            _pct(latest['ROIC(息前税后经营)']), latest['价值创造类型']
        )

    @staticmethod
    def _summary_cashflow(analyzed):
        from mod_05_cashflow_statement import _money, _num_text
        latest = analyzed.iloc[0]
        return '净现比 {0} · 自由现金流 {1}'.format(
            _num_text(latest['净利润现金含量']),
            _money(latest['经营资产自由现金流']),
        )

    # ------------------------------------------------------------------
    def _on_open_dir(self):
        if not self._excel_dir:
            return
        try:
            if sys.platform == 'win32':
                os.startfile(self._excel_dir)  # noqa: S606
            elif sys.platform == 'darwin':
                import subprocess
                subprocess.Popen(['open', self._excel_dir])
            else:
                import subprocess
                subprocess.Popen(['xdg-open', self._excel_dir])
        except OSError as exc:
            QMessageBox.warning(
                self, '打开失败',
                '无法打开目录：{0}\n\n{1}'.format(self._excel_dir, exc),
            )
