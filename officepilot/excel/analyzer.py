from __future__ import annotations

import logging
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

import matplotlib.pyplot as plt
import pandas as pd

from officepilot.exceptions import ExcelAnalysisError
from officepilot.utils import ensure_directory, timestamp


@dataclass
class ExcelAnalysisResult:
    report_path: Path
    chart_paths: list[Path]
    rows: int
    columns: int
    header_row: int


class ExcelAnalyzer:
    def __init__(self, config: dict, logger: logging.Logger):
        self.config = config
        self.logger = logger
        self.output_dir = ensure_directory(config.get("project", {}).get("output_dir", "outputs"))
        excel_config = config.get("excel_analysis", {})
        self.max_header_scan_rows = int(excel_config.get("max_header_scan_rows", 20))
        self.chart_max_numeric_columns = int(excel_config.get("chart_max_numeric_columns", 6))
        plt.style.use("ggplot")

    def analyze(self, excel_path: str | Path, sheet_name: str | int | None = 0) -> ExcelAnalysisResult:
        path = Path(excel_path)
        if not path.exists() or not path.is_file():
            raise ExcelAnalysisError(f"Excel 文件不存在: {path}")
        if path.suffix.lower() not in {".xlsx", ".xls", ".xlsm"}:
            raise ExcelAnalysisError("仅支持 .xlsx、.xls、.xlsm 文件")

        try:
            sheet = 0 if sheet_name in {None, ""} else sheet_name
            header_row = self._detect_header_row(path, sheet)
            data = self._read_excel_with_header(path, sheet, header_row)
        except Exception as exc:
            raise ExcelAnalysisError(f"读取 Excel 失败: {exc}") from exc

        data = self._clean_dataframe(data)
        data = self._infer_column_types(data)
        if data.empty:
            raise ExcelAnalysisError("Excel 表格没有可分析的数据")

        missing = self._missing_values(data)
        numeric_data = data.select_dtypes(include="number")
        numeric_stats = numeric_data.describe().transpose() if not numeric_data.empty else pd.DataFrame()
        chart_paths = self._generate_charts(data, path.stem)
        report_path = self._write_markdown_report(path, data, header_row, missing, numeric_stats, chart_paths)

        self.logger.info("Excel 分析完成: %s", report_path)
        return ExcelAnalysisResult(
            report_path=report_path,
            chart_paths=chart_paths,
            rows=len(data),
            columns=len(data.columns),
            header_row=header_row + 1,
        )

    def _detect_header_row(self, path: Path, sheet_name: str | int) -> int:
        preview = self._read_excel_raw(path, sheet_name, nrows=self.max_header_scan_rows)
        if preview.empty:
            raise ExcelAnalysisError("Excel 预览为空，无法识别表头")

        best_row = 0
        best_score = -1.0
        for row_index, row in preview.iterrows():
            values = [value for value in row.tolist() if pd.notna(value)]
            if not values:
                continue
            text_like = sum(1 for value in values if isinstance(value, str))
            unique_ratio = len(set(map(str, values))) / len(values)
            non_empty_ratio = len(values) / max(len(row), 1)
            score = non_empty_ratio * 2 + unique_ratio + text_like / len(values)
            if score > best_score:
                best_score = score
                best_row = int(row_index)
        self.logger.info("自动识别表头行: 第 %s 行", best_row + 1)
        return best_row

    def _read_excel_raw(self, path: Path, sheet_name: str | int, nrows: int | None = None) -> pd.DataFrame:
        try:
            return pd.read_excel(path, sheet_name=sheet_name, header=None, nrows=nrows)
        except ImportError as exc:
            if path.suffix.lower() != ".xlsx":
                raise
            self.logger.warning("openpyxl 未安装，使用内置 .xlsx 降级读取器: %s", exc)
            data = self._read_xlsx_with_stdlib(path, sheet_name)
            return data.head(nrows) if nrows else data

    def _read_excel_with_header(self, path: Path, sheet_name: str | int, header_row: int) -> pd.DataFrame:
        try:
            return pd.read_excel(path, sheet_name=sheet_name, header=header_row)
        except ImportError as exc:
            if path.suffix.lower() != ".xlsx":
                raise
            self.logger.warning("openpyxl 未安装，使用内置 .xlsx 降级读取器: %s", exc)
            raw = self._read_xlsx_with_stdlib(path, sheet_name)
            if header_row >= len(raw):
                raise ExcelAnalysisError("表头行超出数据范围")
            headers = raw.iloc[header_row].tolist()
            data = raw.iloc[header_row + 1 :].reset_index(drop=True)
            data.columns = headers
            return data

    @staticmethod
    def _read_xlsx_with_stdlib(path: Path, sheet_name: str | int) -> pd.DataFrame:
        namespace = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        rel_namespace = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}

        with zipfile.ZipFile(path) as workbook:
            workbook_xml = ET.fromstring(workbook.read("xl/workbook.xml"))
            rels_xml = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
            rels = {
                rel.attrib["Id"]: rel.attrib["Target"]
                for rel in rels_xml.findall("r:Relationship", rel_namespace)
            }
            sheets = workbook_xml.findall("m:sheets/m:sheet", namespace)
            if not sheets:
                raise ExcelAnalysisError("Excel 文件中未找到工作表")

            if isinstance(sheet_name, int):
                if sheet_name < 0 or sheet_name >= len(sheets):
                    raise ExcelAnalysisError(f"工作表序号超出范围: {sheet_name + 1}")
                sheet = sheets[sheet_name]
            else:
                matched = [item for item in sheets if item.attrib.get("name") == sheet_name]
                if not matched:
                    raise ExcelAnalysisError(f"未找到工作表: {sheet_name}")
                sheet = matched[0]

            rel_id = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = rels.get(rel_id or "")
            if not target:
                raise ExcelAnalysisError("工作表关系信息缺失")
            sheet_path = target.lstrip("/")
            if not sheet_path.startswith("xl/"):
                sheet_path = f"xl/{sheet_path}"

            shared_strings = ExcelAnalyzer._read_shared_strings(workbook, namespace)
            sheet_xml = ET.fromstring(workbook.read(sheet_path))

        rows: list[list[object]] = []
        for row in sheet_xml.findall("m:sheetData/m:row", namespace):
            values: list[object] = []
            for cell in row.findall("m:c", namespace):
                ref = cell.attrib.get("r", "")
                column_index = ExcelAnalyzer._column_index_from_ref(ref)
                while len(values) < column_index:
                    values.append(None)
                values[column_index - 1] = ExcelAnalyzer._cell_value(cell, shared_strings, namespace)
            rows.append(values)

        max_columns = max((len(row) for row in rows), default=0)
        normalized = [row + [None] * (max_columns - len(row)) for row in rows]
        return pd.DataFrame(normalized)

    @staticmethod
    def _read_shared_strings(workbook: zipfile.ZipFile, namespace: dict[str, str]) -> list[str]:
        if "xl/sharedStrings.xml" not in workbook.namelist():
            return []
        root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
        strings: list[str] = []
        for item in root.findall("m:si", namespace):
            parts = [node.text or "" for node in item.findall(".//m:t", namespace)]
            strings.append("".join(parts))
        return strings

    @staticmethod
    def _cell_value(cell: ET.Element, shared_strings: list[str], namespace: dict[str, str]) -> object:
        cell_type = cell.attrib.get("t")
        if cell_type == "inlineStr":
            parts = [node.text or "" for node in cell.findall(".//m:t", namespace)]
            return "".join(parts)

        value_node = cell.find("m:v", namespace)
        if value_node is None or value_node.text is None:
            return None
        raw_value = value_node.text

        if cell_type == "s":
            index = int(raw_value)
            return shared_strings[index] if 0 <= index < len(shared_strings) else raw_value
        if cell_type in {"str", "b"}:
            return raw_value
        try:
            number = float(raw_value)
            return int(number) if number.is_integer() else number
        except ValueError:
            return raw_value

    @staticmethod
    def _column_index_from_ref(cell_ref: str) -> int:
        match = re.match(r"([A-Z]+)", cell_ref.upper())
        if not match:
            return 1
        index = 0
        for char in match.group(1):
            index = index * 26 + (ord(char) - ord("A") + 1)
        return index

    @staticmethod
    def _clean_dataframe(data: pd.DataFrame) -> pd.DataFrame:
        data = data.dropna(axis=0, how="all").dropna(axis=1, how="all")
        columns: list[str] = []
        seen: dict[str, int] = {}
        for index, column in enumerate(data.columns, start=1):
            name = str(column).strip()
            if not name or name.lower().startswith("unnamed"):
                name = f"column_{index}"
            if name in seen:
                seen[name] += 1
                name = f"{name}_{seen[name]}"
            else:
                seen[name] = 1
            columns.append(name)
        data.columns = columns
        return data

    @staticmethod
    def _missing_values(data: pd.DataFrame) -> pd.DataFrame:
        missing_count = data.isna().sum()
        missing_percent = (missing_count / len(data) * 100).round(2)
        return pd.DataFrame(
            {
                "missing_count": missing_count,
                "missing_percent": missing_percent,
            }
        ).sort_values(by="missing_count", ascending=False)

    @staticmethod
    def _infer_column_types(data: pd.DataFrame) -> pd.DataFrame:
        converted = data.copy()
        for column in converted.columns:
            if pd.api.types.is_numeric_dtype(converted[column]):
                continue
            non_empty = converted[column].notna().sum()
            if non_empty == 0:
                continue
            numeric = pd.to_numeric(converted[column], errors="coerce")
            if numeric.notna().sum() / non_empty >= 0.8:
                converted[column] = numeric
        return converted

    def _generate_charts(self, data: pd.DataFrame, stem: str) -> list[Path]:
        chart_dir = ensure_directory(self.output_dir / f"charts_{timestamp()}")
        chart_paths: list[Path] = []

        missing_count = data.isna().sum()
        if missing_count.sum() > 0:
            fig, ax = plt.subplots(figsize=(10, 5))
            missing_count[missing_count > 0].sort_values(ascending=False).plot(kind="bar", ax=ax)
            ax.set_title("Missing Values by Column")
            ax.set_ylabel("Missing Count")
            fig.tight_layout()
            chart_paths.append(self._save_chart(fig, chart_dir / f"{stem}_missing_values.png"))

        numeric_data = data.select_dtypes(include="number")
        if not numeric_data.empty:
            selected_columns = list(numeric_data.columns[: self.chart_max_numeric_columns])
            for column in selected_columns:
                fig, ax = plt.subplots(figsize=(8, 5))
                ax.hist(numeric_data[column].dropna(), bins=10, color="#4C78A8", edgecolor="white")
                ax.set_title(f"Distribution: {column}")
                ax.set_xlabel(str(column))
                ax.set_ylabel("Frequency")
                fig.tight_layout()
                safe_column = "".join(char if char.isalnum() else "_" for char in str(column))
                chart_paths.append(self._save_chart(fig, chart_dir / f"{stem}_{safe_column}_hist.png"))

            if numeric_data.shape[1] >= 2:
                corr = numeric_data.corr(numeric_only=True)
                fig, ax = plt.subplots(figsize=(8, 6))
                image = ax.imshow(corr, cmap="coolwarm", vmin=-1, vmax=1)
                ax.set_xticks(range(len(corr.columns)))
                ax.set_yticks(range(len(corr.index)))
                ax.set_xticklabels(corr.columns, rotation=45, ha="right")
                ax.set_yticklabels(corr.index)
                for row_index in range(len(corr.index)):
                    for column_index in range(len(corr.columns)):
                        ax.text(
                            column_index,
                            row_index,
                            f"{corr.iloc[row_index, column_index]:.2f}",
                            ha="center",
                            va="center",
                            color="black",
                            fontsize=8,
                        )
                fig.colorbar(image, ax=ax, fraction=0.046, pad=0.04)
                ax.set_title("Numeric Correlation Heatmap")
                fig.tight_layout()
                chart_paths.append(self._save_chart(fig, chart_dir / f"{stem}_correlation.png"))

        return chart_paths

    @staticmethod
    def _save_chart(fig: plt.Figure, path: Path) -> Path:
        fig.savefig(path, dpi=150)
        plt.close(fig)
        return path

    def _write_markdown_report(
        self,
        excel_path: Path,
        data: pd.DataFrame,
        header_row: int,
        missing: pd.DataFrame,
        numeric_stats: pd.DataFrame,
        chart_paths: list[Path],
    ) -> Path:
        report_path = self.output_dir / f"excel_analysis_{excel_path.stem}_{timestamp()}.md"
        with report_path.open("w", encoding="utf-8") as file:
            file.write(f"# Excel 数据分析报告：{excel_path.name}\n\n")
            file.write("## 基本信息\n\n")
            file.write(f"- 文件路径：`{excel_path.resolve()}`\n")
            file.write(f"- 自动识别表头行：第 {header_row + 1} 行\n")
            file.write(f"- 数据行数：{len(data)}\n")
            file.write(f"- 数据列数：{len(data.columns)}\n\n")

            file.write("## 字段列表\n\n")
            for column in data.columns:
                file.write(f"- `{column}`\n")
            file.write("\n")

            file.write("## 缺失值统计\n\n")
            file.write(self._dataframe_to_markdown(missing.reset_index(names="column")))
            file.write("\n\n")

            file.write("## 数值列描述性统计\n\n")
            if numeric_stats.empty:
                file.write("未发现可统计的数值列。\n\n")
            else:
                file.write(self._dataframe_to_markdown(numeric_stats.round(4).reset_index(names="column")))
                file.write("\n\n")

            file.write("## 自动生成图表\n\n")
            if not chart_paths:
                file.write("没有生成图表。可能原因：未发现缺失值或数值列。\n")
            else:
                for chart_path in chart_paths:
                    file.write(f"- [{chart_path.name}]({chart_path.as_posix()})\n")

        return report_path

    @staticmethod
    def _dataframe_to_markdown(data: pd.DataFrame) -> str:
        headers = [str(column) for column in data.columns]
        rows = []
        for _, row in data.iterrows():
            rows.append([ExcelAnalyzer._markdown_cell(row[column]) for column in data.columns])

        header_line = "| " + " | ".join(headers) + " |"
        separator = "| " + " | ".join("---" for _ in headers) + " |"
        body = ["| " + " | ".join(row) + " |" for row in rows]
        return "\n".join([header_line, separator, *body])

    @staticmethod
    def _markdown_cell(value: object) -> str:
        if pd.isna(value):
            return ""
        text = str(value)
        return text.replace("|", "\\|").replace("\n", " ")
