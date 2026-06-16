# OfficePilot 测试指南

所有命令默认在项目根目录执行。

## 1. 安装依赖

```bash
pip install -r requirements.txt
```

成功标准：

- 安装过程无报错；
- 以下命令输出 `dependencies ok`：

```bash
python -c "import pandas, openpyxl, matplotlib, yaml, pypdf, docx; print('dependencies ok')"
```

## 2. 语法检查

```bash
python -m compileall .
```

成功标准：

- 命令正常结束；
- 没有 `SyntaxError` 或未处理异常。

## 3. 命令行入口

```bash
python main.py
```

测试步骤：

1. 确认终端显示 OfficePilot 菜单；
2. 确认菜单包含 `Excel/CSV 数据分析并导出报告`、`批量合并 Excel/CSV 文件`、`Word/PDF 文档处理`；
3. 输入 `6`，确认出现文档处理子菜单；
4. 输入 `5` 返回主菜单；
5. 输入 `7` 退出。

成功标准：

- 菜单正常显示；
- 文档处理子菜单正常显示；
- 输入 `7` 后程序正常退出；
- 无 traceback。

## 4. GUI 入口

```bash
python gui.py
```

测试步骤：

1. 确认窗口正常打开；
2. 确认有 `办公自动化`、`Excel/CSV 数据分析`、`文档处理` 三个标签页；
3. 在 `Excel/CSV 数据分析` 页确认存在 `生成 Word 报告` 复选框；
4. 在 `文档处理` 页确认存在 `选择文件夹`、`选择多个文件`、`PDF 合并`、`PDF 拆分`、`PDF 提取文本`、`Word 信息提取`；
5. 关闭窗口。

成功标准：

- GUI 不崩溃；
- 控件显示完整；
- 操作失败时弹窗显示错误原因；
- 文档任务执行时界面不会卡死。

## 5. Excel/CSV 回归测试

### Excel 分析

测试文件：

```text
examples/sample_sales.xlsx
```

成功标准：

- 生成 `outputs/excel_analysis_*.md`；
- 生成 `outputs/excel_analysis_*.xlsx`；
- Excel 结果包含 `basic_info`、`missing_values`、`numeric_statistics`、`outliers`；
- 输入分组字段时包含 `group_statistics`。

### Word 报告自动生成

命令行步骤：

1. 运行 `python main.py`；
2. 输入 `4`；
3. 输入 `examples/sample_sales.xlsx`；
4. 工作表直接回车或输入 `1`；
5. 分组字段输入 `Region`；
6. 在 `是否生成 Word 报告` 提示中输入 `y`。

GUI 步骤：

1. 运行 `python gui.py`；
2. 打开 `Excel/CSV 数据分析` 页；
3. 选择 `examples/sample_sales.xlsx`；
4. 分组字段输入 `Region`；
5. 勾选 `生成 Word 报告`；
6. 点击 `一键分析`。

成功标准：

- 生成 `outputs/excel_analysis_*.docx`；
- 命令行或 GUI 输出框显示 Word 报告路径；
- Word 报告包含基本信息、字段列表、缺失值统计、数值描述性统计、异常值检测、分组统计和自动图表；
- `.docx` 可使用 Word、WPS 或 LibreOffice 打开；
- 不勾选或选择不生成时，不额外生成 Word 报告，原有 Markdown、Excel 和图表输出不受影响。

### CSV 分析

测试文件：

```text
examples/merge_samples/january_sales.csv
```

成功标准：

- CSV 正常读取；
- 输入 `Region` 后生成 `group_statistics`；
- 无编码错误。

### 批量合并

测试文件夹：

```text
examples/merge_samples
```

成功标准：

- 生成 `outputs/merged_excel_csv_*.xlsx`；
- 生成 `outputs/merge_report_*.md`；
- 合并结果包含 `source_file`、`Profit`、`Discount`；
- 示例合并总行数为 8。

## 6. PDF 合并测试

准备至少两个 PDF 文件，放入一个测试文件夹，例如：

```text
outputs/pdf_test
```

命令行步骤：

1. 运行 `python main.py`；
2. 输入 `6`；
3. 输入 `1`；
4. 输入 PDF 测试文件夹路径，或输入多个 PDF 路径并用英文分号 `;` 分隔。

GUI 步骤：

1. 运行 `python gui.py`；
2. 打开 `文档处理` 页；
3. 点击 `选择文件夹` 或 `选择多个文件`；
4. 点击 `PDF 合并`。

成功标准：

- 生成 `outputs/pdf_merged_*.pdf`；
- 生成 `outputs/pdf_merge_report_*.xlsx`；
- Excel 报告记录来源文件、每个文件页数和总页数；
- 日志记录输出路径。

## 7. PDF 拆分测试

准备一个多页 PDF 文件。

成功标准：

- 生成 `outputs/pdf_split_<文件名>_<时间戳>/`；
- 每页生成一个独立 PDF；
- 生成 `outputs/pdf_split_report_*.xlsx`；
- Excel 报告记录每页输出路径。

## 8. PDF 文本提取测试

准备一个包含可复制文本的 PDF 文件。

成功标准：

- 生成 `outputs/pdf_text_*.txt`；
- 生成 `outputs/pdf_text_report_*.xlsx`；
- TXT 文件包含按页分隔的文本；
- Excel 报告记录页数、每页字符数和是否提取到文本。

说明：

- 扫描版 PDF 可能没有可提取文本，此时不会报错，但文本内容可能为空。
- 当前版本不做 OCR，也不依赖外部网络服务。

## 9. Word 基本信息提取测试

准备一个或多个 `.docx` 文件。

命令行步骤：

1. 运行 `python main.py`；
2. 输入 `6`；
3. 输入 `4`；
4. 输入 Word 文件夹路径，或输入多个 `.docx` 路径并用英文分号 `;` 分隔。

GUI 步骤：

1. 运行 `python gui.py`；
2. 打开 `文档处理` 页；
3. 点击 `选择文件夹` 或 `选择多个文件`；
4. 点击 `Word 信息提取`。

成功标准：

- 生成 `outputs/word_info_report_*.xlsx`；
- Excel 中包含 `file_name`、`file_path`、`paragraph_count`、`estimated_word_count`；
- 单个文件失败不会导致整个批次崩溃，报告中会记录失败原因。

## 10. 文件自动化回归测试

### 批量重命名

先复制测试目录：

```powershell
Copy-Item examples\sample_files outputs\rename_test -Recurse -Force
```

成功标准：

- dry-run 生成 `outputs/batch_rename_dry_run_*.csv`；
- 实际执行前有确认；
- 实际执行生成 `outputs/batch_rename_*.csv`；
- 冲突文件不会被覆盖。

### 文件分类

测试目录：

```text
examples/sample_files
```

成功标准：

- 生成 `outputs/classify_files_*.csv`；
- 生成 `outputs/classified_*` 目录；
- GUI 和命令行均显示报告路径。

### 重复文件扫描

测试目录：

```text
examples/sample_files
```

成功标准：

- 生成 `outputs/duplicate_files_*.csv`；
- 示例中的重复文本文件被识别；
- 无未处理异常。

## 11. 日志检查

```powershell
Get-Content outputs\logs\officepilot.log -Tail 30
```

成功标准：

- 日志记录 Excel/CSV、Word/PDF 或文件自动化操作；
- 失败场景有明确错误原因；
- 成功场景记录输出文件路径。
