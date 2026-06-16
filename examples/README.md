# OfficePilot 示例数据

本目录用于存放 OfficePilot 的本地测试文件。

- `sample_sales.xlsx`：示例销售数据，可用于测试 Excel/CSV 分析、分组统计、异常值检测、图表生成和报告导出。
- `merge_samples/january_sales.csv`：v1.1 批量合并测试文件，包含 `Profit` 列。
- `merge_samples/february_sales.csv`：v1.1 批量合并测试文件，包含 `Discount` 列。
- `sample_files/`：文件自动化示例目录，可用于测试批量重命名、文件分类和重复文件查找。

`merge_samples` 下两个 CSV 文件共享 `Region`、`Product`、`Sales`、`Quantity`，但额外字段不同，可验证批量合并时按列名并集合并、空值保留和缺失列报告。

v1.2 的 Word/PDF 功能可使用用户自己的 `.pdf` 和 `.docx` 文件测试。项目不会调用收费 API，也不会依赖外部网络服务处理文档内容。

勾选或选择生成 Word 报告后，`sample_sales.xlsx` 的示例输出通常包括：

```text
outputs/excel_analysis_sample_sales_*.md
outputs/excel_analysis_sample_sales_*.xlsx
outputs/excel_analysis_sample_sales_*.docx
outputs/charts_sample_sales_*/*.png
```

其中 `.docx` 报告会汇总基本信息、字段列表、缺失值、数值统计、异常值、分组统计，并插入自动生成的图表。
