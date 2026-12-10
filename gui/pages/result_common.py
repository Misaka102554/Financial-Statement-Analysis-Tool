# -*- coding: utf-8 -*-
"""结果页公共组件：折线图卡片、图例、结论表行高压缩。"""

import pandas as pd
from PySide6.QtCharts import (
    QCategoryAxis,
    QChart,
    QChartView,
    QLineSeries,
    QValueAxis,
)
from PySide6.QtCore import QMargins, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPen
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

# 图表系列配色
SERIES_COLORS = ('#3A6BFF', '#F2994A', '#27AE60', '#9B51E0', '#EB5757', '#56CCF2', '#BDBDBD')

# 风险提示配色
RISK_OK_BG = '#E9F8EF'
RISK_OK_TEXT = '#1F7A4D'
RISK_WARN_BG = '#FDECEC'
RISK_WARN_TEXT = '#B42318'


def _axis_range(values, unit):
    """纵轴范围：数据贴合刻度，不做垂直居中。"""
    if not values:
        return None
    low, high = min(values), max(values)
    if abs(high - low) < 1e-9:
        low, high = low - 1.0, high + 1.0
    pad = (high - low) * 0.12
    low_bound, high_bound = low - pad, high + pad
    # 占比图非负时下界贴 0
    if unit == '%' and low >= 0:
        low_bound = 0.0
    return low_bound, high_bound


def _build_legend(base_font, series_list, right_names, emphasis):
    """图例按纵轴分组（左轴 / 右轴），强调项加粗。"""
    color_of = {
        name: SERIES_COLORS[index % len(SERIES_COLORS)]
        for index, (name, _values) in enumerate(series_list)
    }

    if right_names:
        groups = [
            ('左轴', [n for n, _v in series_list if n not in right_names]),
            ('右轴', [n for n, _v in series_list if n in right_names]),
        ]
    else:
        groups = [('', [n for n, _v in series_list])]

    holder = QWidget()
    column = QVBoxLayout(holder)
    column.setContentsMargins(0, 0, 0, 0)
    column.setSpacing(2)

    for prefix, names in groups:
        if not names:
            continue
        parts = []
        for name in names:
            text = '<span style="color:{0}">&#9679;</span> {1}'.format(
                color_of[name], name
            )
            if name in emphasis:
                text = '<b>{0}</b>'.format(text)
            parts.append(text)
        line = '　'.join(parts)
        if prefix:
            line = '{0}：{1}'.format(prefix, line)

        label = QLabel(line)
        label.setTextFormat(Qt.RichText)
        label.setAlignment(Qt.AlignCenter)
        font = QFont(base_font)
        font.setPointSize(8)
        label.setFont(font)
        label.setStyleSheet('color: #4B5563;')
        column.addWidget(label)
    return holder


def build_chart_card(base_font, title, years, series_list, unit='%',
                     emphasis=None, split_axis=True):
    """
    构建一张折线图卡片。

    参数
    ----
    base_font : QFont
        用于派生图表文字字体。
    title : str
        卡片标题。
    years : list[int]
        横轴年份。
    series_list : list[(name, Series)]
        折线名称与数值（已换算为图表单位）。
    unit : str
        '%' 或 '亿元'，仅影响刻度格式。
    emphasis : set[str] | None
        需要加粗/加粗线条的系列名。
    split_axis : bool
        True 时量级明显偏小的系列自动挂右轴；False 时统一用单轴。
    """
    emphasis = emphasis or set()

    # 首尾没有任何数据的报告期不画（例如缺上一年数据导致的空年份），避免横轴出现空刻度
    if len(years) > 0 and series_list:
        keep = [
            i for i in range(len(years))
            if any(pd.notna(values.iloc[i]) for _n, values in series_list)
        ]
        if keep and len(keep) != len(years):
            years = [years[i] for i in keep]
            series_list = [
                (name, values.iloc[keep].reset_index(drop=True))
                for name, values in series_list
            ]

    card = QFrame()
    card.setObjectName('Card')
    card.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    layout = QVBoxLayout(card)
    layout.setContentsMargins(12, 10, 12, 10)
    layout.setSpacing(6)

    # 标题行：左侧卡片标题，右侧单位标签
    header_row = QHBoxLayout()
    header_row.setContentsMargins(0, 0, 0, 0)
    title_label = QLabel(title)
    title_label.setObjectName('CardTitle')
    header_row.addWidget(title_label)
    header_row.addStretch(1)
    unit_tag = QLabel('[单位：{0}]'.format(unit))
    unit_tag.setObjectName('UnitTag')
    unit_font = QFont(base_font)
    unit_font.setPointSize(8)
    unit_tag.setFont(unit_font)
    header_row.addWidget(unit_tag)
    layout.addLayout(header_row)

    chart = QChart()
    chart.setBackgroundVisible(False)
    chart.setMargins(QMargins(0, 0, 0, 0))
    chart.legend().setVisible(False)

    label_font = QFont(base_font)
    label_font.setPointSize(8)

    # 横轴：报告周期，仅显示年份
    axis_x = QCategoryAxis()
    axis_x.setLabelsPosition(QCategoryAxis.AxisLabelsPositionOnValue)
    axis_x.setLinePenColor(QColor('#D8DEE9'))
    axis_x.setGridLineColor(QColor('#EEF1F6'))
    axis_x.setLabelsColor(QColor('#6B7280'))
    axis_x.setLabelsFont(label_font)
    for position, year in enumerate(years):
        axis_x.append(str(year), position)

    # 按量级拆分左右轴：明显偏小的系列走右轴
    magnitudes = []
    for name, values in series_list:
        finite_vals = [float(v) for v in values.tolist() if pd.notna(v)]
        magnitudes.append((name, max((abs(v) for v in finite_vals), default=0.0)))
    global_max = max((mag for _n, mag in magnitudes), default=0.0)

    right_names = set()
    if split_axis and global_max > 0:
        right_names = {
            name for name, mag in magnitudes
            if 0 < mag < 0.2 * global_max
        }
    if right_names and len(right_names) == len(series_list):
        right_names = set()

    left_values, right_values = [], []
    for name, values in series_list:
        target = right_values if name in right_names else left_values
        target.extend(float(v) for v in values.tolist() if pd.notna(v))

    axis_y = QValueAxis()
    axis_y.setLabelFormat('%.2f' if unit == '%' else '%.0f')
    axis_y.setGridLineColor(QColor('#EEF1F6'))
    axis_y.setLinePenColor(QColor('#D8DEE9'))
    axis_y.setLabelsColor(QColor('#6B7280'))
    axis_y.setLabelsFont(label_font)
    left_range = _axis_range(left_values, unit)
    if left_range is not None:
        axis_y.setRange(*left_range)

    chart.addAxis(axis_x, Qt.AlignBottom)
    chart.addAxis(axis_y, Qt.AlignLeft)

    axis_right = None
    right_range = _axis_range(right_values, unit)
    if right_names and right_range is not None:
        axis_right = QValueAxis()
        axis_right.setLabelFormat('%.2f' if unit == '%' else '%.0f')
        axis_right.setGridLineVisible(False)
        axis_right.setLinePenColor(QColor('#D8DEE9'))
        axis_right.setLabelsColor(QColor('#6B7280'))
        axis_right.setLabelsFont(label_font)
        axis_right.setRange(*right_range)
        chart.addAxis(axis_right, Qt.AlignRight)

    for position, (name, values) in enumerate(series_list):
        series = QLineSeries()
        series.setName(name)
        pen = QPen(QColor(SERIES_COLORS[position % len(SERIES_COLORS)]))
        pen.setWidthF(3.0 if name in emphasis else 2.0)
        series.setPen(pen)
        series.setPointsVisible(True)
        for x, raw in enumerate(values.tolist()):
            # 缺失值不绘制（如亏损年度比率无意义），避免被误画成 0
            if pd.notna(raw):
                series.append(x, float(raw))
        chart.addSeries(series)
        series.attachAxis(axis_x)
        if axis_right is not None and name in right_names:
            series.attachAxis(axis_right)
        else:
            series.attachAxis(axis_y)

    axis_x.setRange(-0.2, max(len(years) - 1, 0) + 0.2)

    view = QChartView(chart)
    view.setRenderHint(QPainter.Antialiasing)
    view.setStyleSheet('background: transparent; border: none;')
    # 忽略 sizeHint，交给外层布局按等分比例分配高度
    view.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Ignored)
    view.setMinimumHeight(90)
    layout.addWidget(view, 1)

    layout.addWidget(_build_legend(
        base_font, series_list,
        right_names if axis_right is not None else set(),
        emphasis,
    ))
    return card


def compact_rows(table, kinds):
    """按表格可视高度压缩行高：数值可能换行，故普通行允许更高，超限时再压缩。"""
    if not kinds or table.rowCount() == 0:
        return
    available = table.viewport().height()
    if available <= 0:
        return

    weights = []
    for kind in kinds:
        if kind == 'section':
            weights.append(0.72)
        elif kind == 'risk':
            weights.append(2.4)
        else:
            weights.append(1.0)
    base = available / sum(weights)

    heights = []
    for row, weight in enumerate(weights):
        if kinds[row] == 'section':
            heights.append(max(18, int(base * weight)))
        elif kinds[row] == 'risk':
            heights.append(max(40, int(base * weight)))
        else:
            heights.append(max(18, min(40, int(base * weight))))

    # 允许换行后可能超出可视高度：优先压缩普通行，保证不出现滚动条
    overflow = sum(heights) - available
    if overflow > 0:
        item_rows = [i for i, kind in enumerate(kinds) if kind == 'item']
        for _ in range(3):
            if overflow <= 0 or not item_rows:
                break
            cut = min(20, max(1, overflow // len(item_rows) + 1))
            for i in item_rows:
                new_height = max(18, heights[i] - cut)
                overflow -= heights[i] - new_height
                heights[i] = new_height

    for row, height in enumerate(heights):
        table.setRowHeight(row, height)


# ----------------------------------------------------------------------
# 结果页顶部栏公共行为
# ----------------------------------------------------------------------
# 模块按钮顺序固定：资产负债、利润表、现金流量、综合分析
NAV_LABELS_FULL = {
    'mod_02': '资产负债',
    'mod_03': '利润表',
    'mod_04': '综合分析',
    'mod_05': '现金流量',
}
# 非全屏时的紧凑文案
NAV_LABELS_SHORT = {
    'mod_02': '资产',
    'mod_03': '利润',
    'mod_04': '综合',
    'mod_05': '现金',
}


class ResultHeaderMixin:
    """
    结果页顶部栏的公共行为。

    - 返回按钮文案随“回主界面 / 回财务分析”切换，样式为 66CCFF 填充；
    - 非全屏（小窗口 / 半屏）时切换紧凑文案：主界面、资产、利润、现金、综合；
    - 后台补齐其他模块时，在对应按钮上显示加载进度，加载完成前不可触发。
    """

    def _init_header(self, nav_map, open_text='📂 打开报告'):
        self._compact = False
        self._back_kind = 'home'
        self._nav_map = dict(nav_map)
        self._open_text = open_text
        self._subtitle_full = ''
        self._subtitle_short = ''
        self._pending = set()
        self._progress = 0
        self._apply_header_texts()

    @staticmethod
    def _make_current_nav_btn(label):
        """当前页面对应的模块按钮：填充色高亮、不可点击。"""
        btn = QPushButton(label)
        btn.setObjectName('NavCurrentButton')
        btn.setToolTip('当前页面')
        return btn

    # ------------------------------------------------------------------
    # 对外状态接口
    # ------------------------------------------------------------------
    def set_compact(self, compact):
        """窗口非全屏时切换紧凑文案。"""
        if bool(compact) != self._compact:
            self._compact = bool(compact)
            self._apply_header_texts()

    def set_back_kind(self, kind):
        """返回目标：'home'（主界面）或 'overview'（财务分析）。"""
        if kind != self._back_kind:
            self._back_kind = kind
            self._apply_header_texts()

    def set_page_subtitle(self, full_text, short_text=''):
        """右上角信息：全屏显示完整文案，非全屏仅显示年份区间。"""
        self._subtitle_full = full_text
        self._subtitle_short = short_text or full_text
        self._apply_header_texts()

    def set_pending_modules(self, module_keys):
        """标记仍在后台加载的模块：按钮禁用并显示进度。"""
        self._pending = set(module_keys)
        self._progress = 0
        for key in self._pending:
            button = self._nav_map.get(key)
            if button is not None:
                button.setEnabled(False)
                button.setToolTip('模块后台加载中，请稍候')
        self._apply_header_texts()

    def set_module_progress(self, percent):
        """后台加载整体进度（0~100），显示在待加载模块按钮上。"""
        self._progress = max(0, min(100, int(percent)))
        self._apply_header_texts()

    def on_module_loaded(self, module_key):
        """单个模块加载完成：恢复按钮文案，按数据可用性启用。"""
        self._pending.discard(module_key)
        button = self._nav_map.get(module_key)
        if button is not None:
            info = (self._result or {}).get(module_key) or {}
            button.setToolTip('该模块分析失败' if info.get('error') else '')
        if self._result is not None:
            self._refresh_nav_buttons(self._result)
        self._apply_header_texts()

    def clear_pending(self):
        """后台加载整体失败：恢复文案，未加载的模块保持禁用。"""
        self._pending = set()
        self._progress = 0
        if self._result is not None:
            self._refresh_nav_buttons(self._result)
        self._apply_header_texts()

    # ------------------------------------------------------------------
    def _apply_header_texts(self):
        if self._back_kind == 'overview':
            back_text = '财务' if self._compact else '← 返回财务分析'
        else:
            back_text = '主界面' if self._compact else '← 返回主界面'
        self.back_btn.setText(back_text)
        self.open_btn.setText('📂' if self._compact else self._open_text)
        self.subtitle_label.setText(
            self._subtitle_short if self._compact else self._subtitle_full
        )

        labels = NAV_LABELS_SHORT if self._compact else NAV_LABELS_FULL
        for key, button in self._nav_map.items():
            if key in self._pending:
                button.setText('{0} {1}%'.format(labels[key], self._progress))
            else:
                button.setText(labels[key])
