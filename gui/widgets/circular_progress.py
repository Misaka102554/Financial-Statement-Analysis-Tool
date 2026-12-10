# -*- coding: utf-8 -*-
"""旋转式圆形进度条：渐变灰色填充 + 百分比文字。"""

from PySide6.QtCore import QRectF, Qt, QTimer
from PySide6.QtGui import QBrush, QColor, QConicalGradient, QFont, QPainter, QPen
from PySide6.QtWidgets import QWidget


class CircularProgress(QWidget):
    """圆形进度条，弧线颜色为由灰色系组成的锥形渐变，并持续旋转。"""

    def __init__(self, diameter=44, thickness=4, parent=None):
        super().__init__(parent)
        self._diameter = diameter
        self._thickness = thickness
        self._value = 0
        self._angle = 0
        self.setFixedSize(diameter, diameter)

        self._timer = QTimer(self)
        self._timer.setInterval(40)
        self._timer.timeout.connect(self._rotate)
        self._timer.start()

    def set_value(self, value):
        """设置百分比（0~100）。"""
        self._value = max(0, min(100, int(value)))
        self.update()

    def _rotate(self):
        self._angle = (self._angle + 9) % 360
        self.update()

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        pad = self._thickness / 2 + 1
        rect = QRectF(
            pad, pad,
            self._diameter - 2 * pad, self._diameter - 2 * pad,
        )

        # 底环
        base_pen = QPen(QColor('#E4E8F0'), self._thickness)
        base_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(base_pen)
        painter.drawEllipse(rect)

        # 渐变进度弧
        gradient = QConicalGradient(rect.center(), self._angle)
        gradient.setColorAt(0.0, QColor('#6F7A8C'))
        gradient.setColorAt(0.35, QColor('#AAB3C2'))
        gradient.setColorAt(0.7, QColor('#7E8899'))
        gradient.setColorAt(1.0, QColor('#6F7A8C'))
        arc_pen = QPen(QBrush(gradient), self._thickness)
        arc_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(arc_pen)
        painter.drawArc(rect, 90 * 16, -int(360 * 16 * self._value / 100))

        # 百分比文字
        font = QFont(self.font())
        font.setPointSize(7)
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(QColor('#6B7280'))
        painter.drawText(
            rect, Qt.AlignmentFlag.AlignCenter, '{0}%'.format(self._value)
        )
