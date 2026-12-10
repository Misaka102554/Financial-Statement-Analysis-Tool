# -*- coding: utf-8 -*-
"""现金周期示意图（仿《财务报表分析与股票估值》图 10-2）：
   横向时间流，按天数比例绘制存货 / 应收 / 应付 / 营业周期 / 现金周期。
"""

import math

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPen, QPolygonF
from PySide6.QtWidgets import QSizePolicy, QWidget

COLOR_INVENTORY = '#3A6BFF'
COLOR_RECEIVABLE = '#F2994A'
COLOR_PAYABLE = '#9B51E0'
COLOR_CYCLE = '#27AE60'
COLOR_PERIOD = '#6B7280'
COLOR_TEXT = '#374151'
COLOR_LINE = '#9CA3AF'


class CashCycleDiagram(QWidget):
    """单期营业周期与现金周期时间流（仅展示最新一期）。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setMinimumHeight(180)
        self._year = ''
        self._inventory = 0.0
        self._receivable = 0.0
        self._payable = 0.0
        self._cycle = 0.0

    def set_data(self, year, inventory, receivable, payable, cycle):
        def _safe(value):
            try:
                if value != value:  # NaN
                    return 0.0
                return float(value)
            except (TypeError, ValueError):
                return 0.0

        self._year = str(year)
        self._inventory = _safe(inventory)
        self._receivable = _safe(receivable)
        self._payable = _safe(payable)
        self._cycle = _safe(cycle)
        self.update()

    # ------------------------------------------------------------------
    @staticmethod
    def _arrow(painter, start: QPointF, end: QPointF, color=COLOR_LINE):
        """带箭头的直线。"""
        painter.setPen(QPen(QColor(color), 1.2))
        painter.drawLine(start, end)
        angle = math.atan2(end.y() - start.y(), end.x() - start.x())
        size = 5.0
        left = QPointF(
            end.x() - size * math.cos(angle - math.pi / 7),
            end.y() - size * math.sin(angle - math.pi / 7),
        )
        right = QPointF(
            end.x() - size * math.cos(angle + math.pi / 7),
            end.y() - size * math.sin(angle + math.pi / 7),
        )
        painter.setBrush(QColor(color))
        painter.setPen(Qt.NoPen)
        painter.drawPolygon(QPolygonF([end, left, right]))
        painter.setBrush(Qt.NoBrush)

    def _hbracket(self, painter, x1, x2, y, color, label, font):
        """横向区间括号 + 居中文字。"""
        painter.setPen(QPen(QColor(color), 1.4))
        painter.drawLine(QPointF(x1, y), QPointF(x2, y))
        painter.drawLine(QPointF(x1, y - 4), QPointF(x1, y + 4))
        painter.drawLine(QPointF(x2, y - 4), QPointF(x2, y + 4))

        span = max(x2 - x1, 1.0)
        box_width = max(span + 30, 78)
        painter.setFont(font)
        painter.setPen(QColor(color))
        painter.drawText(
            QRectF(x1 - (box_width - span) / 2, y - 17, box_width, 14),
            Qt.AlignCenter,
            label,
        )

    # ------------------------------------------------------------------
    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)

        width = float(self.width())
        height = float(self.height())
        if width < 80 or height < 70:
            painter.end()
            return

        inventory = max(self._inventory, 0.0)
        receivable = max(self._receivable, 0.0)
        payable = max(self._payable, 0.0)
        business_total = max(inventory + receivable, 1.0)

        y_period = 18.0     # 营业周期（最外层）
        y_cash = 42.0       # 现金周期
        y_payable = 66.0    # 应付账款天数
        y_days = 90.0       # 存货 / 应收账款天数

        left = 74.0
        right = width - 26.0
        scale = max(right - left, 60.0) / business_total

        x_arrive = left
        x_sale = left + inventory * scale
        x_end = left + business_total * scale
        x_pay = min(left + payable * scale, x_end)

        y_flow = max(y_days + 66.0, height * 0.55)

        label_font = QFont(self.font())
        label_font.setPointSize(8)
        node_font = QFont(self.font())
        node_font.setPointSize(9)

        # 整体居中：按内容实际高度在控件内垂直居中
        content_top = y_period - 20
        content_bottom = y_flow + 28
        offset = (height - (content_bottom - content_top)) / 2 - content_top
        if offset > 0:
            painter.translate(0, offset)

        # 时间流主线（左 → 右）
        painter.setPen(QPen(QColor(COLOR_LINE), 1.2))
        painter.drawLine(QPointF(x_arrive - 28, y_flow), QPointF(x_end, y_flow))
        self._arrow(
            painter,
            QPointF(x_arrive - 30, y_flow),
            QPointF(x_arrive - 4, y_flow),
        )
        self._arrow(
            painter,
            QPointF(x_sale - 16, y_flow),
            QPointF(x_sale - 1, y_flow),
        )
        self._arrow(
            painter,
            QPointF(x_end - 16, y_flow),
            QPointF(x_end - 1, y_flow),
        )

        # 节点
        painter.setBrush(QColor(COLOR_TEXT))
        painter.setPen(Qt.NoPen)
        for x in (x_arrive, x_sale, x_end):
            painter.drawEllipse(QPointF(x, y_flow), 3.2, 3.2)
        painter.setBrush(Qt.NoBrush)

        def node_text(x, text):
            box = 92.0
            painter.setFont(node_font)
            painter.setPen(QColor(COLOR_TEXT))
            painter.drawText(
                QRectF(
                    min(max(x - box / 2, 0.0), width - box),
                    y_flow + 8, box, 18,
                ),
                Qt.AlignCenter,
                text,
            )

        node_text(x_arrive, '原材料到货')
        node_text(x_sale, '销售')
        node_text(x_end, '收回现金')

        # 订购原材料（流程线起点上方，避免与左侧留白争抢导致截断）
        painter.setFont(node_font)
        painter.setPen(QColor(COLOR_TEXT))
        painter.drawText(
            QRectF(0, y_flow - 32, 120, 16),
            Qt.AlignLeft | Qt.AlignVCenter,
            '订购原材料',
        )

        # 付款给供应商：自流程线向上出箭头
        if payable > 0:
            painter.setBrush(QColor(COLOR_TEXT))
            painter.setPen(Qt.NoPen)
            painter.drawEllipse(QPointF(x_pay, y_flow), 3.2, 3.2)
            painter.setBrush(Qt.NoBrush)
            self._arrow(
                painter,
                QPointF(x_pay, y_flow - 6),
                QPointF(x_pay, y_flow - 34),
                COLOR_LINE,
            )
            painter.setFont(node_font)
            painter.setPen(QColor(COLOR_TEXT))
            painter.drawText(
                QRectF(x_pay + 6, y_flow - 32, 110, 16),
                Qt.AlignLeft | Qt.AlignVCenter,
                '付款给供应商',
            )

            # 应付账款天数
            self._hbracket(
                painter, x_arrive, x_pay, y_payable,
                COLOR_PAYABLE,
                '应付 {0:.0f} 天'.format(payable),
                label_font,
            )

        # 存货 / 应收账款天数
        if inventory > 0:
            self._hbracket(
                painter, x_arrive, x_sale, y_days,
                COLOR_INVENTORY,
                '存货 {0:.0f} 天'.format(inventory),
                label_font,
            )
        if receivable > 0:
            self._hbracket(
                painter, x_sale, x_end, y_days,
                COLOR_RECEIVABLE,
                '应收 {0:.0f} 天'.format(receivable),
                label_font,
            )

        # 营业周期：原材料到货 → 收回现金（最外层）
        self._hbracket(
            painter, x_arrive, x_end, y_period,
            COLOR_PERIOD,
            '营业周期 {0:.0f} 天'.format(business_total),
            label_font,
        )

        # 现金周期：付款给供应商 → 收回现金
        cash_start = x_pay if payable > 0 else x_arrive
        self._hbracket(
            painter, cash_start, x_end, y_cash,
            COLOR_CYCLE,
            '现金周期 {0:.0f} 天'.format(self._cycle),
            label_font,
        )

        # 左下角单位说明（不随内容整体偏移，固定在底部）
        painter.resetTransform()
        painter.setFont(label_font)
        painter.setPen(QColor('#6B7280'))
        painter.drawText(
            QRectF(0, height - 14, 150, 12),
            Qt.AlignLeft | Qt.AlignVCenter,
            '{0} 年 · 单位：天'.format(self._year),
        )
        painter.end()
