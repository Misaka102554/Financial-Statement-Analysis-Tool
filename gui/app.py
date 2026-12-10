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


# ---------------------------------------------------------------------
# 依赖加载：包一层 try/except，没装依赖时给用户友好提示
# ---------------------------------------------------------------------
try:
    from PySide6.QtGui import QFont, QIcon  # noqa: E402
    from PySide6.QtWidgets import QApplication  # noqa: E402

    from gui.analysis_runner import cleanup_cache  # noqa: E402
    from gui.constants import APP_TITLE  # noqa: E402
    from gui.main_window import MainWindow  # noqa: E402
    from gui.theme import STYLE_SHEET  # noqa: E402
except ImportError as _e:
    _install_bat = os.path.join(_ROOT, 'packaging', '安装环境.bat')
    print()
    print('  ✗ 启动失败：缺少依赖模块')
    print('    详细信息：', _e)
    print()
    print('    请双击运行以下文件完成环境安装：')
    print('       ' + _install_bat)
    print()
    if os.name == 'nt':
        try:
            input('    按回车键退出...')
        except EOFError:
            pass
    sys.exit(1)


def create_app(argv=None):
    """创建并配置 QApplication。"""
    app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName(APP_TITLE)
    app.setStyle('Fusion')
    app.setFont(QFont('Microsoft YaHei', 10))
    app.setStyleSheet(STYLE_SHEET)

    # 窗口图标：若 gui/assets/app.ico 存在则设置，PySide6 默认图标兜底
    _icon_path = os.path.join(_ROOT, 'gui', 'assets', 'app.ico')
    if os.path.exists(_icon_path):
        app.setWindowIcon(QIcon(_icon_path))

    # 关闭程序时清除"不保存数据"产生的缓存目录
    app.aboutToQuit.connect(cleanup_cache)
    return app


def main():
    app = create_app()
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == '__main__':
    sys.exit(main())
