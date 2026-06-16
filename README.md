# OfficePilot

OfficePilot 是一个面向个人办公场景的 Python 自动化工具箱，定位为“个人办公自动化与 Excel 数据分析工具箱”。项目同时提供命令行界面和 tkinter 图形界面，适合用于日常文件整理、重复文件排查、Excel 数据质量检查、基础统计分析和自动化报告生成。

本项目强调可直接运行、结构清晰、便于二次开发，适合作为 Python 办公自动化、数据分析和桌面工具开发方向的实践项目。

## 功能总览

| 模块 | 功能 | 输出结果 |
| --- | --- | --- |
| 办公自动化 | 批量重命名文件，支持 dry-run 预览和冲突检测 | CSV 操作报告 |
| 办公自动化 | 按文件类型自动分类，支持复制或移动 | 分类后的文件目录、CSV 操作报告 |
| 办公自动化 | 基于哈希值查找重复文件，支持大文件提示 | CSV 扫描报告 |
| Excel 数据分析 | 读取 Excel 文件并自动识别表头 | Markdown 分析报告 |
| Excel 数据分析 | 统计缺失值、数值列描述性统计 | Markdown 分析报告 |
| Excel 数据分析 | 自动生成缺失值图、直方图、相关性热力图 | PNG 图表文件 |
| 运行界面 | 命令行菜单和 tkinter GUI 双入口 | 终端输出或 GUI 状态提示 |
| 日志系统 | 记录运行状态、错误和输出路径 | `outputs/logs/officepilot.log` |

## 项目截图

截图占位路径如下，后续可将实际运行截图放入对应位置：

```text
docs/images/gui_home.png
docs/images/excel_report.png
```

建议截图内容：

- `docs/images/gui_home.png`：OfficePilot GUI 主界面。
- `docs/images/excel_report.png`：Excel 分析生成的 Markdown 报告或图表结果。

## 环境要求

- Python 3.10 或更高版本
- Windows、macOS 或 Linux
- tkinter：Python 标准库组件，部分 Linux 环境可能需要额外安装系统包

安装依赖：

```bash
pip install -r requirements.txt
```

建议使用虚拟环境：

```bash
python -m venv .venv
```

Windows PowerShell：

```powershell
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

macOS / Linux：

```bash
source .venv/bin/activate
pip install -r requirements.txt
```

## 命令行运行方式

在项目根目录运行：

```bash
python main.py
```

命令行菜单：

```text
1. 批量重命名文件
2. 按文件类型自动分类文件
3. 查找重复文件
4. Excel 数据分析并导出 Markdown 报告
5. 退出
```

按提示输入文件夹路径或 Excel 文件路径即可。所有报告、图表和日志默认保存到 `outputs` 目录。

## GUI 运行方式

在项目根目录运行：

```bash
python gui.py
```

GUI 包含两个模块：

- `办公自动化`：选择文件夹后，可执行批量重命名预览、实际重命名、文件分类和重复文件查找。
- `Excel 数据分析`：选择 Excel 文件后，可一键生成 Markdown 分析报告和基础图表。

GUI 支持：

- 操作前路径检查；
- 操作成功弹窗提示；
- 操作失败弹窗显示错误原因；
- 输出框展示报告和图表路径；
- `清空输出`；
- `打开 outputs 文件夹`；
- 批量重命名执行前二次确认。

## 示例测试流程

项目内置示例数据，可用于快速验证功能。

### 1. Excel 分析测试

命令行方式：

```bash
python main.py
```

操作步骤：

1. 输入 `4`，选择 Excel 数据分析。
2. 输入 `examples/sample_sales.xlsx`。
3. 工作表名称或序号直接回车。
4. 查看 `outputs` 中生成的 Markdown 报告和 PNG 图表。

GUI 方式：

1. 运行 `python gui.py`。
2. 打开 `Excel 数据分析` 页。
3. 点击 `选择文件`，选择 `examples/sample_sales.xlsx`。
4. 点击 `一键分析`。
5. 在输出框查看 Markdown 报告路径和图表数量。

### 2. 文件分类测试

命令行方式：

```bash
python main.py
```

操作步骤：

1. 输入 `2`，选择按文件类型自动分类。
2. 输入 `examples/sample_files`。
3. 输入 `copy`，或直接回车使用默认复制模式。
4. 查看 `outputs/classified_时间戳` 和 `outputs/classify_files_时间戳.csv`。

GUI 方式：

1. 运行 `python gui.py`。
2. 打开 `办公自动化` 页。
3. 点击 `选择文件夹`，选择 `examples/sample_files`。
4. 选择复制或移动模式。
5. 点击 `文件分类`。

### 3. 重复文件扫描测试

操作步骤：

1. 在命令行菜单中选择 `3`，或在 GUI 中点击 `查找重复文件`。
2. 输入或选择 `examples/sample_files`。
3. 示例目录中的 `report.txt` 与 `report_copy.txt` 内容相同，应被识别为重复文件。
4. 查看 `outputs/duplicate_files_时间戳.csv`。

### 4. 批量重命名 dry-run 测试

为避免修改示例目录，建议先复制一份测试目录：

```powershell
Copy-Item examples\sample_files outputs\rename_test -Recurse -Force
```

然后在命令行或 GUI 中选择 `outputs/rename_test` 执行重命名预览。确认无误后再执行实际重命名。

## 输出文件说明

默认输出目录为 `outputs`，可在 `config.yaml` 中调整。

| 输出类型 | 路径示例 | 说明 |
| --- | --- | --- |
| 日志文件 | `outputs/logs/officepilot.log` | 记录运行状态、警告和错误 |
| 重命名预览报告 | `outputs/batch_rename_dry_run_*.csv` | 批量重命名 dry-run 结果 |
| 重命名执行报告 | `outputs/batch_rename_*.csv` | 实际重命名结果 |
| 文件分类报告 | `outputs/classify_files_*.csv` | 文件分类操作记录 |
| 分类输出目录 | `outputs/classified_*` | 按类型整理后的文件 |
| 重复文件报告 | `outputs/duplicate_files_*.csv` | 重复文件扫描结果 |
| Excel 分析报告 | `outputs/excel_analysis_*.md` | Markdown 数据分析报告 |
| Excel 图表目录 | `outputs/charts_*` | 缺失值图、直方图、相关性热力图 |

## 项目结构

```text
OfficePilot/
├── main.py                         # 命令行入口
├── gui.py                          # tkinter GUI 入口
├── README.md                       # 项目说明文档
├── TESTING.md                      # 本地测试说明
├── requirements.txt                # Python 依赖
├── config.yaml                     # 项目配置
├── .gitignore
├── docs/
│   └── images/                     # GitHub README 截图占位
├── examples/
│   ├── README.md
│   ├── sample_sales.xlsx           # Excel 示例数据
│   └── sample_files/               # 文件自动化示例目录
├── outputs/
│   └── .gitkeep                    # 输出目录占位
└── officepilot/
    ├── __init__.py
    ├── config.py                   # 配置加载
    ├── exceptions.py               # 自定义异常
    ├── logger.py                   # 日志初始化
    ├── utils.py                    # 通用工具函数
    ├── automation/
    │   ├── __init__.py
    │   └── file_manager.py         # 文件自动化核心逻辑
    └── excel/
        ├── __init__.py
        └── analyzer.py             # Excel 分析核心逻辑
```

## 配置说明

`config.yaml` 可配置以下内容：

- 项目输出目录；
- 日志级别和日志文件名；
- 文件分类扩展名映射；
- 重命名序号位数；
- 重复文件扫描的大文件提示阈值；
- Excel 表头扫描行数；
- 图表生成的数值列数量上限。

## FAQ

### 1. 为什么运行后没有看到输出文件？

请检查 `outputs` 目录。所有报告、图表和日志默认保存在该目录下。GUI 中也可以点击 `打开 outputs 文件夹` 直接查看。

### 2. 批量重命名会不会直接覆盖已有文件？

不会。项目已加入 dry-run 预览和重名冲突检测。如果目标文件名已存在，会在报告中标记为冲突并跳过。

### 3. 文件分类时为什么不能选择 outputs 目录？

为了避免把程序生成的报告和图表再次分类，项目会拒绝将 `outputs` 或其子目录作为分类输入目录。

### 4. Excel 文件无法读取怎么办？

请确认文件格式为 `.xlsx`、`.xls` 或 `.xlsm`，并已安装 `requirements.txt` 中的依赖。`.xlsx` 推荐使用 `openpyxl` 读取。

### 5. GUI 无法启动怎么办？

请确认当前 Python 环境包含 tkinter。Windows 和 macOS 通常默认包含 tkinter；部分 Linux 发行版需要通过系统包管理器安装。

### 6. 图表中文显示异常怎么办？

当前图表标题以英文为主，减少字体兼容问题。如需中文图表，可在后续版本中增加字体配置。

## 后续开发计划

- 增加 Word、PDF 批量处理能力；
- 增加 Excel 数据清洗、去重、筛选和透视表导出；
- 增加更多图表类型和图表样式配置；
- 增加任务配置保存与历史记录查看；
- 增加单元测试和持续集成配置；
- 增加可执行文件打包说明。

## 简历项目描述

OfficePilot 是一个基于 Python 的个人办公自动化与 Excel 数据分析工具箱，提供命令行和 tkinter 图形界面双入口。项目实现了批量重命名、文件类型分类、重复文件扫描、Excel 表头识别、缺失值统计、描述性统计、自动图表生成和 Markdown 报告导出等功能。项目采用模块化结构，包含配置管理、日志系统、异常处理和示例数据，适合作为 Python 自动化办公、数据分析和桌面应用开发方向的综合实践项目。
