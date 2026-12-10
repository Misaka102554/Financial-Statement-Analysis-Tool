# Misaka 财务分析

> 基于郭永清《财务报表分析与股票估值》开发的 A 股财务分析工具，
> PySide6 图形界面 + AkShare 实时行情 + Excel 报告导出。

---

## ✨ 功能

- **实时行情**：通过 AkShare 拉取东方财富 / 新浪财经的公开接口，无需 API Key
- **四大分析模块**（金额单位：亿元）
  - 资产负债表分析（`mod_02`）
  - 利润表 / 股权价值增加值分析（`mod_03`）
  - 现金流量表分析（`mod_05`）
  - 综合分析（`mod_04`，含现金周期图）
- **风险信号自动识别**：每个模块按规则生成风险标记，概览页横向分栏展示
- **图表可视化**：PySide6 QtCharts 绘制资产结构、利润构成、现金流分布等
- **Excel 报告导出**：每个模块独立输出一个 `.xlsx` 到项目根目录
- **真实进度条**：数据拉取 + 模块分析的端到端进度
- **后台补全**：单模块分析完成后自动后台加载其余模块（可取消）
- **紧凑模式**：窗口小于最大化时自动切换精简文案

## 🖼️ 运行截图

**主首页** — 输入股票代码或名称、选择分析内容（资产负债表 / 利润表 / 现金流量表 / 综合分析），一键启动。

![主首页](gui/assets/screenshots/home.png)

**概览页** — 顶部风险横幅按分析类别横向分栏，中部六张 KPI 卡（营业收入 / 净利润 / ROE / ROIC / 经营现金流 / 股权价值增加值），底部四个模块卡片（带风险徽标与"查看详情"入口）。

![概览页](gui/assets/screenshots/overview.png)

**资产负债表分析** — 左侧核心结论表（含风险提示），右侧四张 QtCharts：资产结构 / 资产期限结构 / 资本结构 / 流动性风险（六年趋势对比）。

![资产负债表分析](gui/assets/screenshots/balance.png)

**利润表分析** — 核心结论表 + 营业收入与毛利 / 营业费用 / 利润与价值创造 三张图表。

![利润表分析](gui/assets/screenshots/profit.png)

**综合分析** — 营运效率 + 回报水平 + ROE 杜邦分解 + **现金周期图**（营业周期 / 现金周期 / 付款 / 收款天数可视化）。

![综合分析](gui/assets/screenshots/comprehensive.png)

## 🛠️ 技术栈

| 组件 | 版本 |
|---|---|
| Python | 3.9 ~ 3.12 |
| PySide6 (QtCharts 内置) | 6.10.3 |
| pandas | 2.3.3 |
| numpy | 2.0.2 |
| akshare | 1.18.88 |
| openpyxl | 3.1.5 |

依赖清单见 [requirements.txt](./requirements.txt)。

## 📦 环境准备

本项目**不打包成 exe**，采用"源码 + 引导脚本"的轻量分发方案。

### 方式 A：一键安装（推荐，首次使用）

1. 安装 Python 3.12（安装时勾选 **Add Python to PATH**）  
   <https://www.python.org/downloads/release/python-3129/>
2. 克隆仓库，打开 `packaging\安装环境.bat`，脚本会自动：
   - 在项目根创建 `.venv`
   - 用清华镜像源安装 `requirements.txt` 全部依赖
   - 自检 PySide6 / pandas / akshare 导入是否正常

### 方式 B：手动安装

```bash
git clone <repo_url>
cd <project_dir>
py -3.12 -m venv .venv
.venv\Scripts\python -m pip install --upgrade pip -i https://pypi.tuna.tsinghua.edu.cn/simple
.venv\Scripts\python -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

## 🚀 启动

首次装完依赖后，任选一种：

| 方式 | 说明 |
|---|---|
| `packaging\启动.bat` | 带控制台窗口，便于查看报错 |
| `packaging\启动（无黑框）.vbs` | 静默启动，无黑框 |
| 右键 `packaging\创建快捷方式.ps1` → 使用 PowerShell 运行 | 自动生成桌面 / 开始菜单快捷方式 |
| `py -3 -m gui.app` | 命令行直接跑 |
| `py -3 main.py --stock 600900 --modules 2,3` | 纯 CLI 模式（批量分析脚本场景） |

## 📁 目录结构

```
├── main.py                    # 主控（CLI 入口，run_all 调度模块）
├── mod_00_language_change.py  # 财务术语中英对照
├── mod_01_stock_utils.py      # 股票名称 / 代码识别
├── mod_02_asset_capital_analysis.py   # 资产负债表分析
├── mod_03_equity_value_added.py       # 利润表 / EVA 分析
├── mod_04_comprehensive_analysis.py    # 综合分析
├── mod_05_cashflow_statement.py        # 现金流量表分析
├── mod_06_data_fetcher.py             # 统一数据拉取（含进度回调）
├── requirements.txt           # 依赖锁定
├── packaging/                 # Windows 引导脚本
│   ├── 安装环境.bat           # 一键创建 .venv + 装依赖 + 自检
│   ├── 启动.bat               # 带控制台启动
│   ├── 启动（无黑框）.vbs     # 静默启动
│   └── 创建快捷方式.ps1       # 桌面 / 开始菜单快捷方式
├── gui/                       # PySide6 图形界面
│   ├── app.py                 # GUI 入口（setWindowIcon / ImportError 提示）
│   ├── main_window.py         # 页面栈 + 返回栈 + 后台补全
│   ├── theme.py               # QSS 样式表
│   ├── constants.py           # 标题 / 模块映射等常量
│   ├── analysis_runner.py     # 线程化的分析 worker
│   ├── pages/                 # 各页面
│   │   ├── home_page.py           # 主界面（含真实进度条）
│   │   ├── overview_page.py       # 概览页（风险分栏）
│   │   ├── result_common.py       # 结果页通用标题 / 图表工具
│   │   ├── balance_result_page.py
│   │   ├── profit_result_page.py
│   │   ├── cashflow_result_page.py
│   │   └── comprehensive_result_page.py
│   ├── widgets/               # 自定义控件
│   │   ├── circular_progress.py   # 自绘环形进度条
│   │   └── cash_cycle_diagram.py  # 现金周期图
│   └── assets/
│       ├── app.ico                # 窗口 / 快捷方式图标
│       └── chart.png              # 图标源图
├── Analysis_res_*/            # 自动生成，已加入 .gitignore
└── stock_name_code_cache.csv  # 本地股票名 → 代码缓存
```

## ⚠️ 注意事项

- **Python 版本**：严格限制 3.9 ~ 3.12。3.13+ 不支持（部分依赖尚未适配）。
- **依赖版本**：`requirements.txt` 锁定版本，不要随意升级。AkShare 接口变动频率较高，升级依赖后若数据拉取失败请优先检查 AkShare 版本。
- **网络**：AkShare 数据来自东方财富 / 新浪财经公开接口，**无需 API Key**，但需要能访问这些站点。
- **金额单位**：所有界面展示和 Excel 报告均以 **亿元** 为单位。
- **结果输出**：Excel 会写到项目根目录的 `Analysis_res_XX_XXX/` 下，已在 `.gitignore` 中忽略。
- **第一次运行**：输入股票代码后 AkShare 会拉取近年财报数据，约需 10~30 秒，后续相同股票会有本地缓存。

## 📧 问题反馈

如果遇到：
- AkShare 数据接口报错 → 请提供报错堆栈 + AkShare 版本号（`pip show akshare`）
- GUI 启动白屏 / 崩溃 → 改用 `启动.bat` 运行并粘贴控制台输出
- 某个模块结果异常 → 请提供股票代码 + 分析年份区间

## 📖 参考

- **《财务报表分析与股票估值》**，郭永清著，复旦大学出版社
- [AkShare 文档](https://akshare.akfamily.xyz/)
- [PySide6 文档](https://doc.qt.io/qtforpython/)

## 📄 License

本项目采用 **CC BY-NC-SA 4.0**（Creative Commons Attribution-NonCommercial-ShareAlike 4.0 International）许可。

### 你可以自由地
- **分享**：以任何媒介或格式复制、再分发本项目
- **改编**：基于本项目进行 Remix、转换、二次创作

### 但必须遵守
- **署名（BY）**：保留版权声明，提供许可证链接，并说明是否有改动
- **非商业（NC）**：不得用于商业目的
- **相同方式分享（SA）**：如果你改编、转换或基于本项目创作，必须采用相同的许可证分发你的成果

完整法律文本见仓库根目录 [`LICENSE`](./LICENSE)，人类可读版本见 [Creative Commons 官网](https://creativecommons.org/licenses/by-nc-sa/4.0/legalcode)。
