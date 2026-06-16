# OfficePilot

OfficePilot 是一个面向个人办公场景的 Python 自动化工具箱，提供命令行和 tkinter GUI 两个入口。当前版本功能覆盖文件自动化、Excel/CSV 数据分析，以及 v1.2 新增的 Word/PDF 批量文档处理。

## 功能总览

| 模块 | 功能 | 输出 |
| --- | --- | --- |
| 文件自动化 | 批量重命名，支持 dry-run 预览和冲突检测 | CSV 操作报告 |
| 文件自动化 | 按文件类型自动分类，支持复制或移动 | 分类目录、CSV 操作报告 |
| 文件自动化 | 基于哈希查找重复文件，支持大文件提示 | CSV 扫描报告 |
| Excel/CSV 分析 | 读取 `.xlsx`、`.xls`、`.xlsm`、`.csv` | Markdown 报告、Excel 分析结果、可选 Word 报告 |
| Excel/CSV 分析 | 缺失值、数值统计、分组统计、IQR 异常值检测 | Excel Sheet、Markdown 摘要、PNG 图表、Word 汇报文档 |
| Excel/CSV 合并 | 合并文件夹下的 Excel/CSV，自动补齐列并添加 `source_file` | 合并 Excel、Markdown 合并报告 |
| Word/PDF 文档处理 | PDF 合并、PDF 拆分、PDF 文本提取、Word 基本信息提取 | PDF、TXT、Excel 结果 |
| GUI | 办公自动化、Excel/CSV 数据分析、文档处理三个标签页 | 输出框、弹窗提示、后台线程执行 |

## 环境要求

- Python 3.10 或更高版本
- Windows、macOS 或 Linux
- tkinter（Python 标准库组件，部分 Linux 发行版需要单独安装系统包）
- 不使用收费 API，不依赖外部网络服务

安装依赖：

```bash
pip install -r requirements.txt
```

v1.2 文档处理依赖：

- `pypdf`：PDF 合并、拆分、文本提取
- `python-docx`：Word `.docx` 基本信息提取

## 命令行运行

在项目根目录执行：

```bash
python main.py
```

菜单包含：

```text
1. 批量重命名文件
2. 按文件类型自动分类文件
3. 查找重复文件
4. Excel/CSV 数据分析并导出报告
5. 批量合并 Excel/CSV 文件
6. Word/PDF 文档处理
7. 退出
```

`Word/PDF 文档处理` 子菜单包含：

```text
1. PDF 合并
2. PDF 拆分
3. PDF 提取文本
4. Word 基本信息提取
5. 返回主菜单
```

PDF 合并和 Word 信息提取支持输入一个文件夹，也支持输入多个文件路径，多个路径使用英文分号 `;` 分隔。

## GUI 运行

在项目根目录执行：

```bash
python gui.py
```

GUI 包含三个标签页：

- `办公自动化`：批量重命名预览、执行重命名、文件分类、重复文件扫描。
- `Excel/CSV 数据分析`：文件选择、工作表名称或序号、分组字段、Word 报告开关、一键分析、批量合并。
- `文档处理`：选择文件夹或多个 Word/PDF 文件，执行 PDF 合并、PDF 拆分、PDF 提取文本、Word 信息提取。

长任务通过后台线程执行。操作完成后，输出框会显示生成的 PDF、TXT、Excel、Markdown 或图表路径；失败时会弹窗显示错误原因。

## v1.1 Excel/CSV 分析

- 支持 `.xlsx`、`.xls`、`.xlsm`、`.csv`。
- CSV 默认使用 `utf-8-sig` 编码读取，失败后自动尝试 `gbk`。
- 分组字段可选，输入后对所有数值列计算 `sum`、`mean`、`count`。
- 使用 IQR 方法检测数值列异常值。
- 分析结果额外导出 Excel，至少包含 `basic_info`、`missing_values`、`numeric_statistics`、`outliers`，输入分组字段时包含 `group_statistics`。
- 可选生成 Word 报告，报告包含标题、基本信息、字段列表、缺失值统计、数值描述性统计、异常值检测、分组统计和自动图表，适合工作汇报场景。

批量合并会读取指定文件夹下的 `.xlsx`、`.xls`、`.xlsm`、`.csv` 文件；列名不完全一致时按列名并集合并，缺失位置保留为空值，并新增 `source_file` 列。

示例数据：

```text
examples/sample_sales.xlsx
examples/merge_samples/january_sales.csv
examples/merge_samples/february_sales.csv
```

### Word 报告自动生成

命令行执行 Excel/CSV 分析时，可按提示选择是否生成 Word 报告；GUI 中可在 `Excel/CSV 数据分析` 页勾选 `生成 Word 报告`。

生成的 Word 报告会保存到 `outputs/excel_analysis_<文件名>_<时间戳>.docx`，并插入本次分析自动生成的图表。输出框或命令行会同时显示 Markdown、Excel、Word 和图表路径。

示例输出：

```text
outputs/excel_analysis_sample_sales_20260616_230000.md
outputs/excel_analysis_sample_sales_20260616_230000.xlsx
outputs/excel_analysis_sample_sales_20260616_230000.docx
outputs/charts_sample_sales_20260616_230000/*.png
```

## v1.2 Word/PDF 文档处理

### PDF 合并

- 输入一个 PDF 文件夹，或选择多个 PDF 文件；
- 按文件名排序或选择顺序合并；
- 输出 `outputs/pdf_merged_*.pdf`；
- 输出 `outputs/pdf_merge_report_*.xlsx`，记录来源文件、页数和总页数。

### PDF 拆分

- 输入一个 PDF 文件；
- 每页拆成一个独立 PDF；
- 输出到 `outputs/pdf_split_<文件名>_<时间戳>/`；
- 输出 `outputs/pdf_split_report_*.xlsx`，记录每页输出路径。

### PDF 提取文本

- 输入一个 PDF 文件；
- 输出 `outputs/pdf_text_<文件名>_<时间戳>.txt`；
- 输出 `outputs/pdf_text_report_*.xlsx`，记录每页字符数和是否提取到文本。

### Word 基本信息提取

- 支持 `.docx`；
- 可输入一个 Word 文件夹，或选择多个 `.docx` 文件；
- 提取文件名、文件路径、段落数、字数估算；
- 输出 `outputs/word_info_report_*.xlsx`。

## 输出文件

默认输出目录为 `outputs`，可在 `config.yaml` 中调整。

| 输出类型 | 路径示例 |
| --- | --- |
| 日志 | `outputs/logs/officepilot.log` |
| 批量重命名 dry-run | `outputs/batch_rename_dry_run_*.csv` |
| 批量重命名执行报告 | `outputs/batch_rename_*.csv` |
| 文件分类报告 | `outputs/classify_files_*.csv` |
| 重复文件报告 | `outputs/duplicate_files_*.csv` |
| Excel/CSV 分析 Markdown | `outputs/excel_analysis_*.md` |
| Excel/CSV 分析 Excel | `outputs/excel_analysis_*.xlsx` |
| Excel/CSV 分析 Word | `outputs/excel_analysis_*.docx` |
| Excel/CSV 分析图表 | `outputs/charts_*/*.png` |
| Excel/CSV 合并 Excel | `outputs/merged_excel_csv_*.xlsx` |
| Excel/CSV 合并 Markdown | `outputs/merge_report_*.md` |
| PDF 合并结果 | `outputs/pdf_merged_*.pdf` |
| PDF 合并报告 | `outputs/pdf_merge_report_*.xlsx` |
| PDF 拆分目录 | `outputs/pdf_split_*` |
| PDF 拆分报告 | `outputs/pdf_split_report_*.xlsx` |
| PDF 文本 | `outputs/pdf_text_*.txt` |
| PDF 文本报告 | `outputs/pdf_text_report_*.xlsx` |
| Word 信息报告 | `outputs/word_info_report_*.xlsx` |

## 项目结构

```text
OfficePilot/
├── main.py
├── gui.py
├── README.md
├── TESTING.md
├── requirements.txt
├── config.yaml
├── examples/
├── outputs/
└── officepilot/
    ├── automation/
    │   └── file_manager.py
    ├── excel/
    │   └── analyzer.py
    ├── report/
    │   └── word_report.py
    └── document/
        └── processor.py
```

## 快速测试

```bash
python -m compileall .
python main.py
python gui.py
```

详细测试步骤见 `TESTING.md`。
