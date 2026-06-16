# OfficePilot 测试指南

本文档用于在本地验证 OfficePilot 的命令行版、tkinter GUI 版以及核心功能是否可正常运行。所有命令默认在项目根目录执行。

## 1. 测试数据路径

项目内置以下测试数据：

| 测试对象 | 路径 | 用途 |
| --- | --- | --- |
| Excel 示例文件 | `examples/sample_sales.xlsx` | 测试 Excel 数据分析、图表生成和 Markdown 报告导出 |
| 文件自动化示例目录 | `examples/sample_files` | 测试文件分类和重复文件扫描 |
| 重命名临时目录 | `outputs/rename_test` | 建议复制生成，用于测试批量重命名，避免修改原始示例 |
| 输出目录 | `outputs` | 保存测试生成的报告、图表、日志和分类结果 |

## 2. 创建虚拟环境

Windows PowerShell：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

macOS / Linux：

```bash
python -m venv .venv
source .venv/bin/activate
```

成功判断标准：

- 命令行前出现虚拟环境标识，例如 `(.venv)`。
- 执行 `python --version` 可以正常显示 Python 版本。

## 3. 安装依赖

```bash
pip install -r requirements.txt
```

成功判断标准：

- 安装过程没有报错。
- 可执行以下命令验证核心依赖：

```bash
python -c "import pandas, openpyxl, matplotlib, yaml; print('dependencies ok')"
```

终端输出 `dependencies ok` 即表示依赖安装成功。

## 4. 基础语法检查

```bash
python -m compileall officepilot main.py gui.py
```

成功判断标准：

- 命令正常结束。
- 没有 `SyntaxError`、`ImportError` 或其他异常。

## 5. 命令行版测试

启动命令：

```bash
python main.py
```

测试步骤：

1. 运行 `python main.py`。
2. 确认终端显示 OfficePilot 菜单。
3. 输入 `5`。
4. 回车退出。

成功判断标准：

- 能看到以下菜单项：
  - `批量重命名文件`
  - `按文件类型自动分类文件`
  - `查找重复文件`
  - `Excel 数据分析并导出 Markdown 报告`
- 输入 `5` 后程序正常退出。
- 没有 traceback 或未处理异常。

## 6. GUI 版测试

启动命令：

```bash
python gui.py
```

测试步骤：

1. 运行 `python gui.py`。
2. 确认窗口正常打开并居中显示。
3. 确认界面包含两个页签：
   - `办公自动化`
   - `Excel 数据分析`
4. 点击 `打开 outputs 文件夹`。
5. 点击 `清空输出`。

成功判断标准：

- GUI 窗口可以正常启动。
- 两个模块页签显示正常。
- `打开 outputs 文件夹` 可以打开或尝试打开 `outputs` 目录。
- `清空输出` 后输出框内容被清空。
- 操作失败时会弹窗提示错误原因，而不是程序崩溃。

## 7. 批量重命名测试

为避免修改原始示例目录，先复制测试目录。

Windows PowerShell：

```powershell
Copy-Item examples\sample_files outputs\rename_test -Recurse -Force
```

macOS / Linux：

```bash
cp -R examples/sample_files outputs/rename_test
```

### 命令行测试步骤

1. 运行 `python main.py`。
2. 输入 `1`，选择批量重命名。
3. 输入 `outputs/rename_test`。
4. 文件名前缀输入 `demo`。
5. 查看 dry-run 预览。
6. 如只测试预览，输入 `n` 取消实际重命名。
7. 如测试实际执行，重新运行并在确认时输入 `y`。

### GUI 测试步骤

1. 运行 `python gui.py`。
2. 打开 `办公自动化` 页。
3. 点击 `选择文件夹`，选择 `outputs/rename_test`。
4. 在重命名前缀中输入 `demo`。
5. 点击 `重命名预览`。
6. 确认预览无误后，点击 `执行重命名`。
7. 在二次确认弹窗中选择确认。

成功判断标准：

- dry-run 阶段生成 `outputs/batch_rename_dry_run_*.csv`。
- 输出框或终端显示预览报告路径。
- 实际执行前会出现二次确认。
- 实际执行后生成 `outputs/batch_rename_*.csv`。
- 文件名被改为类似 `demo_001.txt` 的格式。
- 如目标文件名冲突，报告中应标记为 `conflict`，不会覆盖已有文件。

## 8. 文件分类测试

测试数据路径：

```text
examples/sample_files
```

### 命令行测试步骤

1. 运行 `python main.py`。
2. 输入 `2`，选择按文件类型自动分类。
3. 输入 `examples/sample_files`。
4. 分类方式输入 `copy`。

### GUI 测试步骤

1. 运行 `python gui.py`。
2. 打开 `办公自动化` 页。
3. 点击 `选择文件夹`，选择 `examples/sample_files`。
4. 选择 `复制`。
5. 点击 `文件分类`。

成功判断标准：

- 生成 `outputs/classify_files_*.csv`。
- 生成 `outputs/classified_*` 目录。
- 分类目录中应出现类似 `documents`、`spreadsheets`、`code` 的子目录。
- GUI 输出框显示操作报告路径。
- 操作成功后弹窗提示完成。
- 如果输入目录为 `outputs` 或其子目录，程序应拒绝执行，避免重复分类输出目录。

## 9. 重复文件扫描测试

测试数据路径：

```text
examples/sample_files
```

### 命令行测试步骤

1. 运行 `python main.py`。
2. 输入 `3`，选择查找重复文件。
3. 输入 `examples/sample_files`。

### GUI 测试步骤

1. 运行 `python gui.py`。
2. 打开 `办公自动化` 页。
3. 点击 `选择文件夹`，选择 `examples/sample_files`。
4. 点击 `查找重复文件`。

成功判断标准：

- 生成 `outputs/duplicate_files_*.csv`。
- 报告中应识别 `report.txt` 和 `report_copy.txt` 为重复文件。
- GUI 输出框显示扫描报告路径。
- 操作成功后弹窗提示完成。
- 如果存在超过 `config.yaml` 中 `large_file_warning_mb` 阈值的大文件，程序会记录或提示扫描可能较慢。

## 10. Excel 分析测试

测试数据路径：

```text
examples/sample_sales.xlsx
```

### 命令行测试步骤

1. 运行 `python main.py`。
2. 输入 `4`，选择 Excel 数据分析。
3. 输入 `examples/sample_sales.xlsx`。
4. 工作表名称或序号直接回车。

### GUI 测试步骤

1. 运行 `python gui.py`。
2. 打开 `Excel 数据分析` 页。
3. 点击 `选择文件`，选择 `examples/sample_sales.xlsx`。
4. 工作表名称或序号保持为空。
5. 点击 `一键分析`。

成功判断标准：

- 生成 `outputs/excel_analysis_sample_sales_*.md`。
- 生成 `outputs/charts_*` 图表目录。
- 图表目录中包含 PNG 图表文件。
- 输出框或终端显示：
  - Markdown 报告路径；
  - 图表数量；
  - 数据行数和列数；
  - 自动识别的表头位置。
- GUI 操作成功后弹窗提示完成。

## 11. 输出文件检查

运行任意功能后，检查 `outputs` 目录：

```bash
ls outputs
```

Windows PowerShell：

```powershell
Get-ChildItem outputs
```

成功判断标准：

- 对应功能生成了 CSV、Markdown 或 PNG 文件。
- 日志文件存在：`outputs/logs/officepilot.log`。

查看最近日志：

```powershell
Get-Content outputs\logs\officepilot.log -Tail 20
```

日志成功判断标准：

- 包含操作执行记录。
- 包含生成报告的路径。
- 如果有异常或警告，应记录清楚原因。

## 12. 常见失败情况

| 问题 | 可能原因 | 处理方式 |
| --- | --- | --- |
| `ModuleNotFoundError` | 未安装依赖或虚拟环境未激活 | 激活虚拟环境后运行 `pip install -r requirements.txt` |
| GUI 无法启动 | tkinter 不可用 | 检查 Python 是否包含 tkinter，Linux 可能需要安装系统包 |
| Excel 无法读取 | 文件格式不支持或依赖缺失 | 确认文件为 `.xlsx`、`.xls`、`.xlsm`，并安装依赖 |
| 文件分类被拒绝 | 输入目录是 `outputs` | 改用实际待整理目录，不要选择输出目录 |
| 批量重命名未执行 | dry-run 后取消确认 | 在二次确认时选择继续执行 |
