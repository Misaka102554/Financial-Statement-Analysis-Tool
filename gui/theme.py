# -*- coding: utf-8 -*-
"""配色与全局样式表（Qt Style Sheet）。"""

import os

# 主色与中性色
ACCENT = '#3A6BFF'
ACCENT_HOVER = '#2F5AE0'
ACCENT_PRESSED = '#2750C7'
TEXT_MAIN = '#1F2430'
TEXT_SUB = '#6B7280'
BORDER = '#D8DEE9'
BG_WINDOW = '#F5F7FB'
BG_INPUT = '#FFFFFF'
SUCCESS = '#22C55E'

# QSS 中的图标必须使用绝对路径
_ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets').replace('\\', '/')
ARROW_DOWN = _ASSETS + '/arrow_down.svg'
CHECK_WHITE = _ASSETS + '/check_white.svg'


STYLE_SHEET = f"""
QWidget {{
    color: {TEXT_MAIN};
}}

QMainWindow, QStackedWidget {{
    background: {BG_WINDOW};
}}

/* 按钮/进度条切换容器保持透明，避免出现整条背景 */
QStackedWidget#ActionStack {{
    background: transparent;
}}

/* 页面标题 */
QLabel#PageTitle {{
    font-size: 26px;
    font-weight: 600;
    color: {TEXT_MAIN};
    letter-spacing: 1px;
}}

QLabel#FooterLabel {{
    font-size: 12px;
    color: {TEXT_SUB};
}}

QLabel#HintLabel {{
    font-size: 12px;
    color: {TEXT_SUB};
}}

QLabel#FieldLabel {{
    font-size: 12px;
    color: {TEXT_SUB};
}}

/* 完成提示 */
QLabel#StatusLabel {{
    font-size: 13px;
    color: {TEXT_SUB};
}}

/* 输入框 */
QLineEdit {{
    background: {BG_INPUT};
    border: 1px solid {BORDER};
    border-radius: 10px;
    padding: 10px 14px;
    font-size: 14px;
    selection-background-color: {ACCENT};
    selection-color: #FFFFFF;
}}

QLineEdit:focus {{
    border: 1px solid {ACCENT};
}}

QLineEdit:hover {{
    border: 1px solid #B9C4D6;
}}

QLineEdit:disabled {{
    background: #F2F4F8;
    color: #9AA3B2;
}}

/* 下拉框 */
QComboBox {{
    background: {BG_INPUT};
    border: 1px solid {BORDER};
    border-radius: 10px;
    padding: 10px 14px;
    font-size: 14px;
}}

QComboBox:hover {{
    border: 1px solid #B9C4D6;
}}

QComboBox:focus {{
    border: 1px solid {ACCENT};
}}

QComboBox:disabled {{
    background: #F2F4F8;
    color: #9AA3B2;
}}

QComboBox::drop-down {{
    subcontrol-origin: padding;
    subcontrol-position: center right;
    width: 26px;
    border: none;
}}

QComboBox::down-arrow {{
    image: url("{ARROW_DOWN}");
    width: 12px;
    height: 8px;
    margin-right: 10px;
}}

/* 下拉弹窗容器：去掉自带的外层方框，仅保留列表自身的圆角背景 */
QComboBox QFrame {{
    background: transparent;
    border: none;
}}

QComboBox QAbstractItemView {{
    background: {BG_INPUT};
    border: 1px solid {BORDER};
    border-radius: 10px;
    padding: 4px;
    outline: 0;
    selection-background-color: #EAF0FF;
    selection-color: {TEXT_MAIN};
}}

QComboBox QAbstractItemView::item {{
    min-height: 30px;
    padding: 2px 8px;
    border: none;
    outline: 0;
}}

QComboBox QAbstractItemView::item:selected {{
    background: #EAF0FF;
    border: none;
}}

/* 主按钮 */
QPushButton#PrimaryButton {{
    background: {ACCENT};
    color: #FFFFFF;
    border: none;
    border-radius: 10px;
    padding: 11px 26px;
    font-size: 14px;
    font-weight: 600;
}}

QPushButton#PrimaryButton:hover {{
    background: {ACCENT_HOVER};
}}

QPushButton#PrimaryButton:pressed {{
    background: {ACCENT_PRESSED};
}}

QPushButton#PrimaryButton:disabled {{
    background: #B9C7F0;
}}

/* 正方形复选框：灰色描边、勾选后绿色填充 */
QCheckBox {{
    font-size: 13px;
    color: {TEXT_SUB};
    spacing: 8px;
}}

QCheckBox::indicator {{
    width: 16px;
    height: 16px;
    border: 1px solid #B9C2D0;
    border-radius: 2px;
    background: {BG_INPUT};
}}

QCheckBox::indicator:hover {{
    border: 1px solid #8E99AB;
}}

QCheckBox::indicator:checked {{
    background: {SUCCESS};
    border: 1px solid {SUCCESS};
    image: url("{CHECK_WHITE}");
}}

/* 结果页 */
QLabel#ResultTitle {{
    font-size: 20px;
    font-weight: 600;
    color: {TEXT_MAIN};
}}

QLabel#CardTitle {{
    font-size: 14px;
    font-weight: 600;
    color: {TEXT_MAIN};
}}

QFrame#Card {{
    background: #FFFFFF;
    border: 1px solid #E3E8F0;
    border-radius: 12px;
}}

QPushButton#GhostButton {{
    background: #FFFFFF;
    color: {TEXT_SUB};
    border: 1px solid {BORDER};
    border-radius: 8px;
    padding: 6px 14px;
    font-size: 13px;
}}

QPushButton#GhostButton:hover {{
    border: 1px solid {ACCENT};
    color: {ACCENT};
}}

/* 结果页返回主界面 / 返回财务分析按钮：66CCFF 填充 */
QPushButton#HomeButton {{
    background: #66CCFF;
    color: #10344A;
    border: none;
    border-radius: 8px;
    padding: 6px 14px;
    font-size: 13px;
    font-weight: 600;
}}

QPushButton#HomeButton:hover {{
    background: #4FC2F5;
}}

QPushButton#HomeButton:pressed {{
    background: #3CB4E8;
}}

/* 结果页顶部模块跳转（小号胶囊按钮） */
QPushButton#NavButton {{
    background: transparent;
    color: {TEXT_SUB};
    border: 1px solid #E3E8F0;
    border-radius: 6px;
    padding: 3px 10px;
    font-size: 12px;
}}

QPushButton#NavButton:hover {{
    color: {ACCENT};
    border-color: {ACCENT};
    background: #F5F8FF;
}}

QPushButton#NavButton:disabled {{
    color: #C4CBD8;
    border-color: #EDF0F5;
}}

/* 当前页面所属模块：填充高亮 */
QPushButton#NavCurrentButton {{
    background: {ACCENT};
    color: #FFFFFF;
    border: 1px solid {ACCENT};
    border-radius: 6px;
    padding: 3px 10px;
    font-size: 12px;
    font-weight: 600;
}}

/* 图表单位标签 */
QLabel#UnitTag {{
    font-size: 11px;
    color: #9AA3B2;
}}

/* 综合概览：KPI 卡片 */
QFrame#KpiCard {{
    background: #FFFFFF;
    border: 1px solid #E3E8F0;
    border-radius: 12px;
}}

QLabel#KpiTitle {{
    font-size: 12px;
    color: {TEXT_SUB};
}}

QLabel#KpiValue {{
    font-size: 22px;
    font-weight: 600;
    color: {TEXT_MAIN};
}}

QLabel#KpiHint {{
    font-size: 11px;
    color: #9AA3B2;
}}

/* 综合概览：模块入口卡片 */
QFrame#ModuleCard {{
    background: #FFFFFF;
    border: 1px solid #E3E8F0;
    border-radius: 12px;
}}

QFrame#ModuleCard:hover {{
    border-color: {ACCENT};
    background: #FAFBFF;
}}

QLabel#ModuleTitle {{
    font-size: 15px;
    font-weight: 600;
    color: {TEXT_MAIN};
}}

QLabel#ModuleText {{
    font-size: 12px;
    color: {TEXT_SUB};
}}

QTableWidget#ConclusionTable {{
    background: transparent;
    border: none;
    font-size: 12px;
}}

QTableWidget#ConclusionTable::item {{
    padding: 1px 6px;
    border-bottom: 1px solid #F0F3F8;
}}

QTableWidget QHeaderView::section {{
    background: #F3F6FB;
    color: #4B5563;
    font-weight: 600;
    padding: 7px 8px;
    border: none;
    border-bottom: 1px solid #E3E8F0;
}}

/* 状态栏 */
QStatusBar {{
    background: #EEF2F9;
    color: {TEXT_SUB};
    font-size: 12px;
}}

QStatusBar::item {{
    border: none;
}}

/* 对话框 */
QMessageBox {{
    background: #FFFFFF;
}}

QMessageBox QPushButton {{
    background: {ACCENT};
    color: #FFFFFF;
    border: none;
    border-radius: 8px;
    padding: 7px 20px;
    min-width: 64px;
}}

QMessageBox QPushButton:hover {{
    background: {ACCENT_HOVER};
}}
"""
