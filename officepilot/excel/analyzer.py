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
from officepilot.report.word_report import WordReportGenerator
from officepilot.utils import ensure_directory, timestamp


@dataclass
class ExcelAnalysisResult:
    report_path: Path
    excel_result_path: Path
    word_report_path: Path | None
    chart_paths: list[Path]
    rows: int
    columns: int
    header_row: int


@dataclass
class MergeResult:
    merged_excel_path: Path
    report_path: Path
    source_files: list[Path]
    rows: int
    columns: int


class ExcelAnalyzer:
    SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".csv"}

    def __init__(self, config: dict, logger: logging.Logger):
        self.config = config
        self.logger = logger
        self.output_dir = ensure_directory(config.get("project", {}).get("output_dir", "outputs"))
        excel_config = config.get("excel_analysis", {})
        self.max_header_scan_rows = int(excel_config.get("max_header_scan_rows", 20))
        self.chart_max_numeric_columns = int(excel_config.get("chart_max_numeric_columns", 6))
        plt.style.use("ggplot")

    def analyze(
        self,
        excel_path: str | Path,
        sheet_name: str | int | None = 0,
        group_field: str | None = None,
        generate_word_report: bool = False,
    ) -> ExcelAnalysisResult:
        path = self._validate_table_file(excel_path)

        try:
            sheet = 0 if sheet_name in {None, ""} else sheet_name
            header_row = self._detect_header_row(path, sheet)
            data = self._read_table_with_header(path, sheet, header_row)
        except Exception as exc:
            raise ExcelAnalysisError(f"璇诲彇 Excel/CSV 澶辫触: {exc}") from exc

        data = self._clean_dataframe(data)
        data = self._infer_column_types(data)
        if data.empty:
            raise ExcelAnalysisError("琛ㄦ牸娌℃湁鍙垎鏋愮殑鏁版嵁")

        missing = self._missing_values(data)
        numeric_data = data.select_dtypes(include="number")
        numeric_stats = numeric_data.describe().transpose() if not numeric_data.empty else pd.DataFrame()
        outlier_summary, outlier_details = self._detect_outliers(data)
        group_stats = self._group_statistics(data, group_field)
        chart_paths = self._generate_charts(data, path.stem)
        excel_result_path = self._write_excel_analysis_result(
            path,
            data,
            header_row,
            missing,
            numeric_stats,
            outlier_summary,
            outlier_details,
            group_stats,
            group_field,
        )
        report_path = self._write_markdown_report(
            path,
            data,
            header_row,
            missing,
            numeric_stats,
            chart_paths,
            outlier_summary,
            group_stats,
            group_field,
            excel_result_path,
        )

        word_report_path: Path | None = None
        if generate_word_report:
            word_report_path = WordReportGenerator(self.output_dir, self.logger).generate_excel_analysis_report(
                source_path=path,
                data=data,
                header_row=header_row,
                missing=missing,
                numeric_stats=numeric_stats,
                outlier_summary=outlier_summary,
                group_stats=group_stats,
                group_field=group_field,
                chart_paths=chart_paths,
                excel_result_path=excel_result_path,
                markdown_report_path=report_path,
            )

        self.logger.info("Excel/CSV 鍒嗘瀽瀹屾垚: markdown=%s excel=%s", report_path, excel_result_path)
        return ExcelAnalysisResult(
            report_path=report_path,
            word_report_path=word_report_path,
            excel_result_path=excel_result_path,
            chart_paths=chart_paths,
            rows=len(data),
            columns=len(data.columns),
            header_row=header_row + 1,
        )

    def merge_files(self, folder_path: str | Path) -> MergeResult:
        folder = Path(folder_path)
        if not folder.exists() or not folder.is_dir():
            raise ExcelAnalysisError(f"鏂囦欢澶逛笉瀛樺湪: {folder}")

        files = [
            path
            for path in sorted(folder.iterdir())
            if path.is_file()
            and path.suffix.lower() in self.SUPPORTED_EXTENSIONS
            and not path.name.startswith("~$")
        ]
        if not files:
            raise ExcelAnalysisError("鏂囦欢澶逛腑娌℃湁鍙悎骞剁殑 .xlsx銆?xls銆?xlsm 鎴?.csv 鏂囦欢")

        frames: list[pd.DataFrame] = []
        columns_by_file: dict[str, list[str]] = {}
        row_counts: dict[str, int] = {}
        for path in files:
            try:
                header_row = self._detect_header_row(path, 0)
                data = self._read_table_with_header(path, 0, header_row)
                data = self._clean_dataframe(data)
                data = self._infer_column_types(data)
                if "source_file" in data.columns:
                    data = self._rename_existing_source_file_column(data)
                columns_by_file[path.name] = list(data.columns)
                row_counts[path.name] = len(data)
                data.insert(0, "source_file", path.name)
                frames.append(data)
            except Exception as exc:
                self.logger.exception("鍚堝苟璇诲彇澶辫触: %s", path)
                raise ExcelAnalysisError(f"璇诲彇寰呭悎骞舵枃浠跺け璐? {path.name}: {exc}") from exc

        merged = pd.concat(frames, ignore_index=True, sort=False)
        all_columns = sorted({column for columns in columns_by_file.values() for column in columns})
        missing_rows = []
        for file_name, columns in columns_by_file.items():
            missing_columns = [column for column in all_columns if column not in columns]
            missing_rows.append(
                {
                    "source_file": file_name,
                    "row_count": row_counts[file_name],
                    "missing_column_count": len(missing_columns),
                    "missing_columns": ", ".join(missing_columns),
                }
            )
        missing_report = pd.DataFrame(missing_rows)
        file_summary = pd.DataFrame(
            {"source_file": file_name, "row_count": row_counts[file_name]}
            for file_name in columns_by_file
        )

        run_time = timestamp()
        merged_excel_path = self.output_dir / f"merged_excel_csv_{run_time}.xlsx"
        report_path = self.output_dir / f"merge_report_{run_time}.md"
        self._write_merge_workbook(merged_excel_path, merged, file_summary, missing_report)
        self._write_merge_report(report_path, folder, files, merged, missing_report)
        self.logger.info("鎵归噺鍚堝苟瀹屾垚: excel=%s markdown=%s", merged_excel_path, report_path)
        return MergeResult(
            merged_excel_path=merged_excel_path,
            report_path=report_path,
            source_files=files,
            rows=len(merged),
            columns=len(merged.columns),
        )

    def _validate_table_file(self, excel_path: str | Path) -> Path:
        path = Path(excel_path)
        if not path.exists() or not path.is_file():
            raise ExcelAnalysisError(f"Excel/CSV 鏂囦欢涓嶅瓨鍦? {path}")
        if path.suffix.lower() not in self.SUPPORTED_EXTENSIONS:
            raise ExcelAnalysisError("浠呮敮鎸?.xlsx銆?xls銆?xlsm銆?csv 鏂囦欢")
        return path

    def _detect_header_row(self, path: Path, sheet_name: str | int) -> int:
        preview = self._read_table_raw(path, sheet_name, nrows=self.max_header_scan_rows)
        if preview.empty:
            raise ExcelAnalysisError("表格预览为空，无法识别表头")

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

    def _read_table_raw(self, path: Path, sheet_name: str | int, nrows: int | None = None) -> pd.DataFrame:
        if path.suffix.lower() == ".csv":
            return self._read_csv_with_fallback(path, header=None, nrows=nrows)
        return self._read_excel_raw(path, sheet_name, nrows=nrows)

    def _read_table_with_header(self, path: Path, sheet_name: str | int, header_row: int) -> pd.DataFrame:
        if path.suffix.lower() == ".csv":
            return self._read_csv_with_fallback(path, header=header_row)
        return self._read_excel_with_header(path, sheet_name, header_row)

    def _read_excel_raw(self, path: Path, sheet_name: str | int, nrows: int | None = None) -> pd.DataFrame:
        try:
            return pd.read_excel(path, sheet_name=sheet_name, header=None, nrows=nrows)
        except ImportError as exc:
            if path.suffix.lower() != ".xlsx":
                raise
            self.logger.warning("openpyxl 鏈畨瑁咃紝浣跨敤鍐呯疆 .xlsx 闄嶇骇璇诲彇鍣? %s", exc)
            data = self._read_xlsx_with_stdlib(path, sheet_name)
            return data.head(nrows) if nrows else data

    def _read_excel_with_header(self, path: Path, sheet_name: str | int, header_row: int) -> pd.DataFrame:
        try:
            return pd.read_excel(path, sheet_name=sheet_name, header=header_row)
        except ImportError as exc:
            if path.suffix.lower() != ".xlsx":
                raise
            self.logger.warning("openpyxl 鏈畨瑁咃紝浣跨敤鍐呯疆 .xlsx 闄嶇骇璇诲彇鍣? %s", exc)
            raw = self._read_xlsx_with_stdlib(path, sheet_name)
            if header_row >= len(raw):
                raise ExcelAnalysisError("表头行超出数据范围")
            headers = raw.iloc[header_row].tolist()
            data = raw.iloc[header_row + 1 :].reset_index(drop=True)
            data.columns = headers
            return data

    def _read_csv_with_fallback(
        self,
        path: Path,
        header: int | None | str = "infer",
        nrows: int | None = None,
    ) -> pd.DataFrame:
        last_error: Exception | None = None
        for encoding in ("utf-8-sig", "gbk"):
            try:
                return pd.read_csv(path, encoding=encoding, header=header, nrows=nrows)
            except UnicodeDecodeError as exc:
                last_error = exc
                self.logger.warning("CSV 浣跨敤 %s 缂栫爜璇诲彇澶辫触锛屽噯澶囧皾璇曚笅涓€缂栫爜: %s", encoding, exc)
        raise ExcelAnalysisError(f"CSV 鏂囦欢缂栫爜鏃犳硶璇嗗埆: {last_error}")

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
                    raise ExcelAnalysisError(f"宸ヤ綔琛ㄥ簭鍙疯秴鍑鸿寖鍥? {sheet_name + 1}")
                sheet = sheets[sheet_name]
            else:
                matched = [item for item in sheets if item.attrib.get("name") == sheet_name]
                if not matched:
                    raise ExcelAnalysisError(f"鏈壘鍒板伐浣滆〃: {sheet_name}")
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
    def _rename_existing_source_file_column(data: pd.DataFrame) -> pd.DataFrame:
        replacement = "source_file_original"
        suffix = 2
        while replacement in data.columns:
            replacement = f"source_file_original_{suffix}"
            suffix += 1
        return data.rename(columns={"source_file": replacement})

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

    @staticmethod
    def _detect_outliers(data: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
        numeric_data = data.select_dtypes(include="number")
        summary_rows: list[dict[str, object]] = []
        detail_frames: list[pd.DataFrame] = []
        detail_columns = ["source_row", "outlier_column", "outlier_value", "lower_bound", "upper_bound", *data.columns]

        if numeric_data.empty:
            return pd.DataFrame(columns=["column", "outlier_count", "lower_bound", "upper_bound"]), pd.DataFrame(
                columns=detail_columns
            )

        for column in numeric_data.columns:
            series = numeric_data[column].dropna()
            if series.empty:
                lower_bound = pd.NA
                upper_bound = pd.NA
                mask = pd.Series(False, index=data.index)
            else:
                q1 = series.quantile(0.25)
                q3 = series.quantile(0.75)
                iqr = q3 - q1
                lower_bound = q1 - 1.5 * iqr
                upper_bound = q3 + 1.5 * iqr
                mask = (numeric_data[column] < lower_bound) | (numeric_data[column] > upper_bound)

            outlier_count = int(mask.sum())
            summary_rows.append(
                {
                    "column": column,
                    "outlier_count": outlier_count,
                    "lower_bound": lower_bound,
                    "upper_bound": upper_bound,
                }
            )
            if outlier_count:
                details = data.loc[mask].copy()
                details.insert(0, "upper_bound", upper_bound)
                details.insert(0, "lower_bound", lower_bound)
                details.insert(0, "outlier_value", numeric_data.loc[mask, column])
                details.insert(0, "outlier_column", column)
                details.insert(0, "source_row", details.index + 1)
                detail_frames.append(details)

        summary = pd.DataFrame(summary_rows)
        details = pd.concat(detail_frames, ignore_index=True, sort=False) if detail_frames else pd.DataFrame(
            columns=detail_columns
        )
        return summary, details

    @staticmethod
    def _group_statistics(data: pd.DataFrame, group_field: str | None) -> pd.DataFrame:
        field = (group_field or "").strip()
        if not field:
            return pd.DataFrame()
        if field not in data.columns:
            raise ExcelAnalysisError(f"鍒嗙粍瀛楁涓嶅瓨鍦? {field}")

        numeric_columns = [column for column in data.select_dtypes(include="number").columns if column != field]
        if not numeric_columns:
            return pd.DataFrame({"message": [f"鍒嗙粍瀛楁 {field} 鍙敤锛屼絾娌℃湁鍙粺璁＄殑鏁板€煎垪"]})

        grouped = data.groupby(field, dropna=False)[numeric_columns].agg(["sum", "mean", "count"])
        grouped.columns = [f"{column}_{stat}" for column, stat in grouped.columns]
        return grouped.reset_index()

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

    def _write_excel_analysis_result(
        self,
        source_path: Path,
        data: pd.DataFrame,
        header_row: int,
        missing: pd.DataFrame,
        numeric_stats: pd.DataFrame,
        outlier_summary: pd.DataFrame,
        outlier_details: pd.DataFrame,
        group_stats: pd.DataFrame,
        group_field: str | None,
    ) -> Path:
        result_path = self.output_dir / f"excel_analysis_{source_path.stem}_{timestamp()}.xlsx"
        basic_info = pd.DataFrame(
            [
                {"item": "source_file", "value": str(source_path.resolve())},
                {"item": "file_type", "value": source_path.suffix.lower()},
                {"item": "header_row", "value": header_row + 1},
                {"item": "row_count", "value": len(data)},
                {"item": "column_count", "value": len(data.columns)},
                {"item": "group_field", "value": (group_field or "").strip()},
            ]
        )
        missing_output = missing.reset_index(names="column")
        numeric_output = (
            numeric_stats.round(4).reset_index(names="column")
            if not numeric_stats.empty
            else pd.DataFrame({"message": ["娌℃湁鍙粺璁＄殑鏁板€煎垪"]})
        )
        outlier_output = (
            outlier_details
            if not outlier_details.empty
            else pd.DataFrame({"message": ["娌℃湁妫€娴嬪埌寮傚父鍊硷紝鎴栨病鏈夊彲妫€娴嬬殑鏁板€煎垪"]})
        )

        with pd.ExcelWriter(result_path, engine="openpyxl") as writer:
            basic_info.to_excel(writer, sheet_name="basic_info", index=False)
            missing_output.to_excel(writer, sheet_name="missing_values", index=False)
            numeric_output.to_excel(writer, sheet_name="numeric_statistics", index=False)
            outlier_output.to_excel(writer, sheet_name="outliers", index=False)
            outlier_summary.to_excel(writer, sheet_name="outlier_summary", index=False)
            if (group_field or "").strip():
                group_output = group_stats if not group_stats.empty else pd.DataFrame({"message": ["娌℃湁鍒嗙粍缁熻缁撴灉"]})
                group_output.to_excel(writer, sheet_name="group_statistics", index=False)
        return result_path

    def _write_markdown_report(
        self,
        excel_path: Path,
        data: pd.DataFrame,
        header_row: int,
        missing: pd.DataFrame,
        numeric_stats: pd.DataFrame,
        chart_paths: list[Path],
        outlier_summary: pd.DataFrame,
        group_stats: pd.DataFrame,
        group_field: str | None,
        excel_result_path: Path,
    ) -> Path:
        report_path = self.output_dir / f"excel_analysis_{excel_path.stem}_{timestamp()}.md"
        with report_path.open("w", encoding="utf-8") as file:
            file.write(f"# Excel/CSV 数据分析报告：{excel_path.name}\n\n")
            file.write("## 基本信息\n\n")
            file.write(f"- 文件路径：`{excel_path.resolve()}`\n")
            file.write(f"- 文件类型：`{excel_path.suffix.lower()}`\n")
            file.write(f"- 自动识别表头行：第 {header_row + 1} 行\n")
            file.write(f"- 数据行数：{len(data)}\n")
            file.write(f"- 数据列数：{len(data.columns)}\n")
            file.write(f"- Excel 分析结果：`{excel_result_path.resolve()}`\n\n")

            file.write("## 字段列表\n\n")
            for column in data.columns:
                file.write(f"- `{column}`\n")
            file.write("\n")

            file.write("## 缺失值统计\n\n")
            file.write(self._dataframe_to_markdown(missing.reset_index(names="column")))
            file.write("\n\n")

            file.write("## 数值描述性统计\n\n")
            if numeric_stats.empty:
                file.write("未发现可统计的数值列。\n\n")
            else:
                file.write(self._dataframe_to_markdown(numeric_stats.round(4).reset_index(names="column")))
                file.write("\n\n")

            file.write("## 分组统计\n\n")
            field = (group_field or "").strip()
            if not field:
                file.write("未输入分组字段，已跳过分组统计。\n\n")
            elif group_stats.empty:
                file.write(f"分组字段 `{field}` 未生成统计结果。\n\n")
            else:
                file.write(f"- 分组字段：`{field}`\n\n")
                file.write(self._dataframe_to_markdown(group_stats.round(4)))
                file.write("\n\n")

            file.write("## 异常值检测\n\n")
            if outlier_summary.empty:
                file.write("未发现数值列，已跳过 IQR 异常值检测。\n\n")
            else:
                file.write("使用 IQR 方法：低于 Q1 - 1.5 * IQR 或高于 Q3 + 1.5 * IQR 的值判定为异常值。\n\n")
                file.write(self._dataframe_to_markdown(outlier_summary.round(4)))
                file.write("\n\n")

            file.write("## 自动生成图表\n\n")
            if not chart_paths:
                file.write("没有生成图表。可能原因：未发现缺失值或数值列。\n")
            else:
                for chart_path in chart_paths:
                    file.write(f"- [{chart_path.name}]({chart_path.as_posix()})\n")

        return report_path

    @staticmethod
    def _write_merge_workbook(
        output_path: Path,
        merged: pd.DataFrame,
        file_summary: pd.DataFrame,
        missing_report: pd.DataFrame,
    ) -> None:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            merged.to_excel(writer, sheet_name="merged_data", index=False)
            file_summary.to_excel(writer, sheet_name="file_summary", index=False)
            missing_report.to_excel(writer, sheet_name="missing_columns", index=False)

    def _write_merge_report(
        self,
        report_path: Path,
        folder: Path,
        files: list[Path],
        merged: pd.DataFrame,
        missing_report: pd.DataFrame,
    ) -> None:
        with report_path.open("w", encoding="utf-8") as file:
            file.write(f"# Excel/CSV 批量合并报告：{folder.name}\n\n")
            file.write("## 基本信息\n\n")
            file.write(f"- 输入文件夹：`{folder.resolve()}`\n")
            file.write(f"- 合并文件数：{len(files)}\n")
            file.write(f"- 总行数：{len(merged)}\n")
            file.write(f"- 总列数：{len(merged.columns)}\n\n")

            file.write("## 已合并文件\n\n")
            for path in files:
                file.write(f"- `{path.name}`\n")
            file.write("\n")

            file.write("## 缺失列情况\n\n")
            if missing_report["missing_column_count"].sum() == 0:
                file.write("所有文件列名一致，已直接纵向合并。\n")
            else:
                file.write("部分文件列名不完全一致，已按列名并集合并，缺失位置保留为空值。\n\n")
                file.write(self._dataframe_to_markdown(missing_report))
                file.write("\n")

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
