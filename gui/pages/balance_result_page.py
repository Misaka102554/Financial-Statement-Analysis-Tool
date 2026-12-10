# -*- coding: utf-8 -*-
"""资产负债表（模块 2）结果页：左侧结论表 + 右侧四张折线图。"""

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
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QMessageBox,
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


class BalanceResultPage(ResultHeaderMixin, QWidget):
    """资产负债表（模块 2）结果页。"""

    back_requested = Signal()
    # 请求跳转到其他模块详情页：参数为 main_window 的 PAGE_* 常量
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

        # 模块跳转按钮组（仅在有对应模块数据时启用）
        self.nav_group = QWidget()
        self.nav_layout = QHBoxLayout(self.nav_group)
        self.nav_layout.setContentsMargins(0, 0, 0, 0)
        self.nav_layout.setSpacing(6)
        self.nav_btn_balance = self._make_current_nav_btn('资产负债')
        self.nav_btn_profit = self._make_nav_btn('利润表', 'PAGE_PROFIT_RESULT')
        self.nav_btn_cashflow = self._make_nav_btn('现金流量', 'PAGE_CASHFLOW_RESULT')
        self.nav_btn_comprehensive = self._make_nav_btn('综合分析', 'PAGE_COMPREHENSIVE_RESULT')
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

        # 主体：左表格 + 右图表（2×2）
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
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Interactive)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 172)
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
        from mod_02_asset_capital_analysis import _money, _num_text, _pct, _risk_flags

        self._result = result
        analyzed = result['mod_02']['analyzed']
        stock_name = result.get('stock_name', '')
        stock_code = result.get('stock_code', '')

        # 打开 Excel 按钮
        self._excel_path = (result.get('mod_02') or {}).get('excel_path')
        self.open_btn.setEnabled(bool(self._excel_path and os.path.exists(self._excel_path)))
        self.open_btn.setToolTip(
            '打开报告：{0}'.format(self._excel_path) if self._excel_path else '本次未导出 Excel'
        )

        # 模块跳转按钮：仅在有对应模块数据时启用
        self._refresh_nav_buttons(result)

        self.title_label.setText('{0}（{1}）资产资本分析'.format(stock_name, stock_code))
        years = [ts.year for ts in analyzed.index]
        latest = analyzed.iloc[0]
        self.set_page_subtitle(
            '最新年度 {0} 年 · 分析区间 {1}~{2}'.format(
                years[0], min(years), max(years)
            ),
            '{0}~{1}'.format(min(years), max(years)),
        )

        flags = _risk_flags(latest, analyzed)
        self._fill_table(latest, analyzed, flags, _money, _pct, _num_text)
        self._fill_charts(analyzed)

    # ------------------------------------------------------------------
    # 打开 Excel / 模块跳转（公共工具，所有结果页同模板）
    # ------------------------------------------------------------------
    def _make_nav_btn(self, label, target_name):
        """创建一个 GhostButton，点击发射 module_nav_requested。"""
        btn = QPushButton(label)
        btn.setObjectName('NavButton')
        btn.setCursor(Qt.PointingHandCursor)
        btn.setEnabled(False)
        btn.clicked.connect(lambda _checked=False, t=target_name: self.module_nav_requested.emit(t))
        return btn

    def _refresh_nav_buttons(self, result):
        """根据 result 里有哪些模块数据，启用对应的跳转按钮。"""
        has_mod = lambda key: key in result and isinstance(result[key], dict) and 'analyzed' in result[key] and not result[key].get('error')
        self.nav_btn_profit.setEnabled(has_mod('mod_03'))
        self.nav_btn_comprehensive.setEnabled(has_mod('mod_04'))
        self.nav_btn_cashflow.setEnabled(has_mod('mod_05'))

    def _on_open_excel(self):
        """用系统默认程序打开 Excel 报告。"""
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

        # 风险提示放在表头之后的第一行
        body.append(('risk', '风险提示', '；'.join(flags) or '未发现明显风险信号'))

        body.append(('section', '基本信息'))
        body.append(('item', '最新年度', str(analyzed.index[0].year)))
        body.append(
            ('item', '分析区间',
             '{0}~{1}'.format(analyzed.index[-1].year, analyzed.index[0].year))
        )
        body.append(('item', '资产结构类型', latest['资产结构类型']))
        body.append(('item', '资本结构类型', latest['资本结构类型']))
        body.append(('item', '资产资本结构', latest['资产资本结构类型']))

        body.append(('section', '资产结构'))
        if latest['金融类公司指标'] > 0.30:
            body.append(
                ('item', '发放贷款及垫款/资产总额',
                 '{0}（{1}）'.format(_pct(latest['金融类公司指标']), latest['资产结构类型']))
            )
        else:
            body.append(
                ('item', '经营资产占比',
                 '{0}（{1}）'.format(_pct(latest['经营资产占比']), latest['资产结构类型']))
            )
            body.append(
                ('item', '长期经营资产占经营资产',
                 _pct(latest['长期经营资产占经营资产']))
            )
            body.append(
                ('item', '周转性经营投入占经营资产',
                 _pct(latest['周转性经营投入占经营资产']))
            )
            body.append(
                ('item', '金融资产占比', _pct(latest['金融资产占比']))
            )
            body.append(
                ('item', '长期股权投资占比', _pct(latest['长期股权投资占比']))
            )
        if latest['结构指标提示']:
            body.append(('item', '结构指标提示', latest['结构指标提示']))

        body.append(('section', '资本结构'))
        body.append(
            ('item', '有息债务率',
             '{0}（{1}）'.format(_pct(latest['有息债务率']), latest['资本结构类型']))
        )
        body.append(('item', '股权资本比率', _pct(latest['股权资本比率'])))
        body.append(
            ('item', '财务杠杆',
             '{0} 倍（{1}）'.format(_num_text(latest['财务杠杆倍数']),
                                   latest['财务杠杆判断']))
        )

        body.append(('section', '流动性风险'))
        body.append(
            ('item', '长期融资净值',
             '{0}（{1}）'.format(_money(latest['长期融资净值']),
                                latest['长期融资策略']))
        )
        body.append(
            ('item', '短期融资净值',
             '{0}（{1}）'.format(_money(latest['短期融资净值']),
                                latest['短期融资策略']))
        )
        long_term_rate = _pct(latest['周转性经营投入长期化率'])
        if long_term_rate == '不适用':
            long_term_value = latest['周转性经营投入长期化率判断']
        else:
            long_term_value = '{0}（{1}）'.format(
                long_term_rate, latest['周转性经营投入长期化率判断']
            )
        body.append(('item', '周转性经营投入长期化率', long_term_value))
        body.append(('item', '流动比率', _num_text(latest['流动比率'])))
        body.append(('item', '速动比率', _num_text(latest['速动比率'])))
        body.append(('item', '传统营运资本', _money(latest['传统营运资本'])))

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

        # 行高按可用高度自适应，保证全部内容在屏幕内显示、不出现滚动条
        self._compact_rows()
        QTimer.singleShot(0, self._compact_rows)

    # ------------------------------------------------------------------
    # 行高自适应
    # ------------------------------------------------------------------
    def _compact_rows(self):
        """按表格可视高度压缩行高，风险行适当加高，整体不出现竖向滚动。"""
        compact_rows(self.table, getattr(self, '_row_kinds', []))

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        self._compact_rows()

    # ------------------------------------------------------------------
    # 右侧四张折线图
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
            ('资产类别结构', [
                ('经营资产占比', asc['经营资产占比'] * 100),
                ('金融资产占比', asc['金融资产占比'] * 100),
                ('长期股权投资占比', asc['长期股权投资占比'] * 100),
            ], '%'),
            ('资产期限结构', [
                ('短期资产占比', asc['短期资产占比'] * 100),
                ('长期资产占比', asc['长期资产占比'] * 100),
            ], '%'),
            ('资本结构', [
                ('有息债务率', asc['有息债务率'] * 100),
                ('股权资本比率', asc['股权资本比率'] * 100),
            ], '%'),
            ('流动性风险', [
                # analyzed 中金额单位为“元”，图表统一换算为“亿元”
                ('长期融资净值', asc['长期融资净值'] / 1e8),
                ('短期融资净值', asc['短期融资净值'] / 1e8),
            ], '亿元'),
        ]

        for index, (title, series_list, unit) in enumerate(charts):
            card = self._build_chart_card(title, years, series_list, unit)
            self._chart_layout.addWidget(card, index // 2, index % 2)

    def _build_chart_card(self, title, years, series_list, unit):
        return build_chart_card(self.font(), title, years, series_list, unit)
