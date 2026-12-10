# -*- coding: utf-8 -*-
"""界面常量：标题、页脚、分析内容选项与模块映射。"""

APP_TITLE = 'Misaka 10021 的 财务分析'
APP_MIN_SIZE = (860, 520)
APP_DEFAULT_SIZE = (980, 600)

FOOTER_TEXT = '本程序基于《财务报表分析与股票估值》（郭永清） 开发'

# 下拉列表可选项：(显示名, 需要运行的模块, 需要输出 Excel 的模块)
# 2 资产资本表、3 股权价值增加表、4 综合分析、5 现金流量表
# 部分选项依赖上游模块取数，但只输出下游模块自己的 Excel
ANALYSIS_OPTIONS = [
    ('财务报表综合分析', [2, 3, 4, 5], [2, 3, 4, 5]),
    ('资产负债表分析', [2], [2]),
    ('利润表分析', [3], [3]),
    ('现金流量表分析', [3, 5], [5]),
    ('资产负债表和利润表综合分析', [2, 3, 4], [4]),
]

INPUT_PLACEHOLDER = '请输入股票名称或代码'

# 下拉框未选择时显示的提示（仅作为占位文字，不进入下拉列表）
MODULE_PLACEHOLDER = '请选择分析内容'

INVALID_STOCK_TIP = '无法识别，请重试'
NO_MODULE_TIP = '请选择分析内容'

SAVE_OPTION_TEXT = '是否保存数据'
DONE_TEXT = '分析完成'
RUNNING_TEXT = '分析中'


def modules_for(label):
    """按下拉列表显示名返回 (需要运行的模块, 需要导出的模块)。"""
    for name, mods, export_mods in ANALYSIS_OPTIONS:
        if name == label:
            return list(mods), list(export_mods)
    return [], []
