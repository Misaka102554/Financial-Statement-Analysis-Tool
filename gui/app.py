# -*- coding: utf-8 -*-
"""
gui/app.py
==========
图形界面启动入口。

用法
----
    python -m gui.app
    python gui/app.py
"""

import os
import sys

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from PySide6.QtGui import QFont  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from gui.analysis_runner import cleanup_cache  # noqa: E402
from gui.constants import APP_TITLE  # noqa: E402
from gui.main_window import MainWindow  # noqa: E402
from gui.theme import STYLE_SHEET  # noqa: E402


def create_app(argv=None):
    """创建并配置 QApplication。"""
    app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName(APP_TITLE)
    app.setStyle('Fusion')
    app.setFont(QFont('Microsoft YaHei', 10))
    app.setStyleSheet(STYLE_SHEET)
    # 关闭程序时清除“不保存数据”产生的缓存目录
    app.aboutToQuit.connect(cleanup_cache)
    return app


def main():
    app = create_app()
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == '__main__':
    sys.exit(main())
