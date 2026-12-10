# -*- coding: utf-8 -*-
"""综合分析（模块 4）结果页：左侧结论表 + 右侧三张折线图。"""

import os
import sys

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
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
    build_chart_card,
    compact_rows,
)
from gui.widgets.cash_cycle_diagram import CashCycleDiagram  # noqa: E402


class ComprehensiveResultPage(ResultHeaderMixin, QWidget):
    """资产负债表和利润表综合分析（模块 4）结果页。"""

    back_requested = Signal()
    module_nav_requested = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._chart_layout = None
        self._row_kinds = []
        self._excel_path = None
        self._result = None
        self._build_ui()

    # ------------------------------------------------------------------
    # 界面骨架
    # ------------------------------------------------------------------
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(26, 18, 26, 18)
        root.setSpacing(14)

        # 第一行：返回 + 模块跳转（顺序：资产负债→利润表→现金流量→综合分析）
        top_row = QHBoxLayout()
        top_row.setSpacing(14)

        self.back_btn = QPushButton('← 返回主界面')
        self.back_btn.setObjectName('HomeButton')
        self.back_btn.setCursor(Qt.PointingHandCursor)
        self.back_btn.clicked.connect(self.back_requested.emit)
        top_row.addWidget(self.back_btn)

        self.nav_group = QWidget()
        self.nav_layout = QHBoxLayout(self.nav_group)
        self.nav_layout.setContentsMargins(0, 0, 0, 0)
        self.nav_layout.setSpacing(6)
        self.nav_btn_balance = self._make_nav_btn('资产负债', 'PAGE_BALANCE_RESULT')
        self.nav_btn_profit = self._make_nav_btn('利润表', 'PAGE_PROFIT_RESULT')
        self.nav_btn_cashflow = self._make_nav_btn('现金流量', 'PAGE_CASHFLOW_RESULT')
        self.nav_btn_comprehensive = self._make_current_nav_btn('综合分析')
        for btn in (
            self.nav_btn_balance,
            self.nav_btn_profit,
            self.nav_btn_cashflow,
            self.nav_btn_comprehensive,
        ):
            self.nav_layout.addWidget(btn)
        top_row.addWidget(self.nav_group)
        top_row.addStretch(1)

        self.open_btn = QPushButton('📂 打开报告')
        self.open_btn.setObjectName('GhostButton')
        self.open_btn.setCursor(Qt.PointingHandCursor)
        self.open_btn.clicked.connect(self._on_open_excel)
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

        self._init_header(
            {
                'mod_02': self.nav_btn_balance,
                'mod_03': self.nav_btn_profit,
                'mod_04': self.nav_btn_comprehensive,
                'mod_05': self.nav_btn_cashflow,
            },
            open_text='📂 打开报告',
        )

        body = QHBoxLayout()
        body.setSpacing(16)

        table_card = QFrame()
        table_card.setObjectName('Card')
        table_col = QVBoxLayout(table_card)
        table_col.setContentsMargins(16, 14, 16, 16)
        table_col.setSpacing(10)

        table_title = QLabel('核心结论')
        table_title.setObjectName('CardTitle')
        table_col.addWidget(table_title)

        self.table = QTableWidget(0, 2)
        self.table.setObjectName('ConclusionTable')
        self.table.setHorizontalHeaderLabels(['指标', '数值'])
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionMode(QTableWidget.NoSelection)
        self.table.setFocusPolicy(Qt.NoFocus)
        self.table.setShowGrid(False)
        self.table.setWordWrap(True)
        header_view = self.table.horizontalHeader()
        header_view.setSectionResizeMode(0, QHeaderView.Interactive)
        header_view.setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 150)
        table_col.addWidget(self.table, 1)

        # 左侧 1/3，右侧图表 2/3
        body.addWidget(table_card, 1)

        self.chart_host = QWidget()
        self._chart_layout = QGridLayout(self.chart_host)
        self._chart_layout.setContentsMargins(0, 0, 0, 0)
        self._chart_layout.setSpacing(14)
        # 四等分：两列两行均分
        self._chart_layout.setColumnStretch(0, 1)
        self._chart_layout.setColumnStretch(1, 1)
        self._chart_layout.setRowStretch(0, 1)
        self._chart_layout.setRowStretch(1, 1)
        body.addWidget(self.chart_host, 2)

        root.addLayout(body, 1)

    # ------------------------------------------------------------------
    # 数据填充
    # ------------------------------------------------------------------
    def load(self, result: dict):
        """载入 main.run_all 的返回结果并刷新页面。"""
        from mod_04_comprehensive_analysis import (
            _money,
            _num_text,
            _pct,
            _risk_flags,
        )

        self._result = result
        analyzed = result['mod_04']['analyzed']
        stock_name = result.get('stock_name', '')
        stock_code = result.get('stock_code', '')

        self._excel_path = (result.get('mod_04') or {}).get('excel_path')
        self.open_btn.setEnabled(bool(self._excel_path and os.path.exists(self._excel_path)))
        self.open_btn.setToolTip(
            '打开报告：{0}'.format(self._excel_path) if self._excel_path else '本次未导出 Excel'
        )

        self._refresh_nav_buttons(result)

        self.title_label.setText(
            '{0}（{1}）综合分析'.format(stock_name, stock_code)
        )
        years = [ts.year for ts in analyzed.index]
        latest = analyzed.iloc[0]
        self.set_page_subtitle(
            '最新年度 {0} 年 · 分析区间 {1}~{2}'.format(
                years[0], min(years), max(years)
            ),
            '{0}~{1}'.format(min(years), max(years)),
        )

        flags = _risk_flags(latest)
        self._fill_table(latest, analyzed, flags, _money, _pct, _num_text)
        self._fill_charts(analyzed)

    # ------------------------------------------------------------------
    # 打开 Excel / 模块跳转
    # ------------------------------------------------------------------
    def _make_nav_btn(self, label, target_name):
        btn = QPushButton(label)
        btn.setObjectName('NavButton')
        btn.setCursor(Qt.PointingHandCursor)
        btn.setEnabled(False)
        btn.clicked.connect(lambda _checked=False, t=target_name: self.module_nav_requested.emit(t))
        return btn

    def _refresh_nav_buttons(self, result):
        has_mod = lambda key: key in result and isinstance(result[key], dict) and 'analyzed' in result[key] and not result[key].get('error')
        self.nav_btn_balance.setEnabled(has_mod('mod_02'))
        self.nav_btn_profit.setEnabled(has_mod('mod_03'))
        self.nav_btn_cashflow.setEnabled(has_mod('mod_05'))

    def _on_open_excel(self):
        if not self._excel_path:
            return
        try:
            if sys.platform == 'win32':
                os.startfile(self._excel_path)  # noqa: S606
            elif sys.platform == 'darwin':
                import subprocess
                subprocess.Popen(['open', self._excel_path])
            else:
                import subprocess
                subprocess.Popen(['xdg-open', self._excel_path])
        except OSError as exc:
            QMessageBox.warning(
                self, '打开失败',
                '无法打开文件：{0}\n\n{1}'.format(self._excel_path, exc),
            )

    # ------------------------------------------------------------------
    # 左侧结论表
    # ------------------------------------------------------------------
    def _fill_table(self, latest, analyzed, flags, _money, _pct, _num_text):
        body = []

        body.append(('risk', '风险提示', '；'.join(flags) or '未发现明显风险信号'))

        body.append(('section', '基本信息'))
        body.append(('item', '最新年度', str(analyzed.index[0].year)))
        body.append(
            ('item', '分析区间',
             '{0}~{1}'.format(analyzed.index[-1].year, analyzed.index[0].year))
        )

        body.append(('section', '营运效率'))
        body.append(
            ('item', '经营资产周转率',
             '{0} 次/年'.format(_num_text(latest['经营资产周转率'])))
        )
        body.append(
            ('item', '长期经营资产周转率',
             '{0} 次/年'.format(_num_text(latest['长期经营资产周转率'])))
        )
        body.append(
            ('item', '现金周期',
             '{0} 天（存货 {1} 天 + 应收 {2} 天 - 应付 {3} 天）'.format(
                 _num_text(latest['现金周期(天)']),
                 _num_text(latest['存货周转天数']),
                 _num_text(latest['应收账款周转天数']),
                 _num_text(latest['应付账款周转天数']),
             ))
        )

        body.append(('section', '回报水平'))
        body.append(
            ('item', 'ROIC(经营)',
             '{0}（{1}）'.format(
                 _pct(latest['ROIC(息前税后经营)']), latest['ROIC 判断']))
        )
        body.append(
            ('item', '金融资产收益率', _pct(latest['金融资产收益率']))
        )
        body.append(
            ('item', '长期股权投资收益率', _pct(latest['长期股权投资收益率']))
        )
        body.append(('item', '税后债务成本', _pct(latest['税后债务成本'])))
        body.append(
            ('item', 'ROE(杜邦)',
             '{0} = 经营 {1} + 金融 {2} + 投资 {3} + 债务抵减 {4}'.format(
                 _pct(latest['ROE(杜邦)']),
                 _pct(latest['杜邦分解_经营贡献']),
                 _pct(latest['杜邦分解_金融贡献']),
                 _pct(latest['杜邦分解_投资贡献']),
                 _pct(latest['杜邦分解_债务成本抵减']),
             ))
        )

        body.append(('section', '价值判断'))
        body.append(('item', '价值创造类型', latest['价值创造类型']))
        body.append(
            ('item', '股权价值增加值',
             '{0}（{1}）'.format(
                 _money(latest['(50)股权价值增加值']), latest['价值判断']))
        )

        self.table.setRowCount(len(body))
        self._row_kinds = []
        for row, entry in enumerate(body):
            kind = entry[0]
            self._row_kinds.append(kind)
            if kind == 'section':
                item = QTableWidgetItem(entry[1])
                item.setBackground(QColor('#F3F6FB'))
                font = QFont(self.font())
                font.setBold(True)
                item.setFont(font)
                item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
                self.table.setItem(row, 0, item)
                self.table.setSpan(row, 0, 1, 2)
                continue

            label = entry[1]
            value = entry[2]

            label_item = QTableWidgetItem(label)
            value_item = QTableWidgetItem(str(value))
            label_item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            value_item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            value_item.setToolTip(str(value))

            if kind == 'risk':
                is_ok = value == '未发现明显风险信号'
                bg = QColor(RISK_OK_BG if is_ok else RISK_WARN_BG)
                fg = QColor(RISK_OK_TEXT if is_ok else RISK_WARN_TEXT)
                font = QFont(self.font())
                font.setBold(True)
                for item in (label_item, value_item):
                    item.setBackground(bg)
                    item.setForeground(fg)
                    item.setFont(font)

            self.table.setItem(row, 0, label_item)
            self.table.setItem(row, 1, value_item)

        self._compact_rows()
        QTimer.singleShot(0, self._compact_rows)

    def _compact_rows(self):
        """按表格可视高度压缩行高，保证一屏显示、无滚动条。"""
        compact_rows(self.table, getattr(self, '_row_kinds', []))

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        self._compact_rows()

    # ------------------------------------------------------------------
    # 右侧三张折线图
    # ------------------------------------------------------------------
    def _fill_charts(self, analyzed):
        while self._chart_layout.count():
            item = self._chart_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

        asc = analyzed.sort_index()
        years = [ts.year for ts in asc.index]

        charts = [
            ('营运效率', [
                ('经营资产周转率', asc['经营资产周转率']),
                ('长期经营资产周转率', asc['长期经营资产周转率']),
                ('周转性经营投入周转率', asc['周转性经营投入周转率']),
            ], '%', set()),
            ('回报水平', [
                ('ROIC(经营)', asc['ROIC(息前税后经营)'] * 100),
                ('ROE(杜邦)', asc['ROE(杜邦)'] * 100),
                ('金融资产收益率', asc['金融资产收益率'] * 100),
                ('税后债务成本', asc['税后债务成本'] * 100),
            ], '%', set()),
            ('ROE（杜邦分解）', [
                ('ROE(杜邦)', asc['ROE(杜邦)'] * 100),
                ('经营贡献', asc['杜邦分解_经营贡献'] * 100),
                ('金融贡献', asc['杜邦分解_金融贡献'] * 100),
                ('投资贡献', asc['杜邦分解_投资贡献'] * 100),
                ('债务成本抵减', asc['杜邦分解_债务成本抵减'] * 100),
            ], '%', {'ROE(杜邦)'}),
        ]

        for index, (title, series_list, unit, marks) in enumerate(charts):
            card = build_chart_card(
                self.font(), title, years, series_list, unit, marks,
                split_axis=False,
            )
            self._chart_layout.addWidget(card, index // 2, index % 2)

        # 第四幅：现金周期按书中时间条形式展示最新一期
        self._chart_layout.addWidget(self._build_cash_cycle_card(asc), 1, 1)

    def _build_cash_cycle_card(self, asc):
        """现金周期示意图（仅最新一期），替代折线图。"""
        latest = asc.iloc[-1]
        year = asc.index[-1].year

        card = QFrame()
        card.setObjectName('Card')
        layout = QVBoxLayout(card)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(6)

        title = QLabel('现金周期（{0} 年）'.format(year))
        title.setObjectName('CardTitle')
        layout.addWidget(title)

        diagram = CashCycleDiagram()
        diagram.set_data(
            year,
            latest['存货周转天数'],
            latest['应收账款周转天数'],
            latest['应付账款周转天数'],
            latest['现金周期(天)'],
        )
        layout.addWidget(diagram, 1)
        return card
