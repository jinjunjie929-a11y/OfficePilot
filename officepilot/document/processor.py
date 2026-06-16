from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pandas as pd

from officepilot.exceptions import DocumentProcessingError
from officepilot.utils import ensure_directory, timestamp


@dataclass
class PdfMergeResult:
    merged_pdf_path: Path
    excel_report_path: Path
    source_files: list[Path]
    page_count: int


@dataclass
class PdfSplitResult:
    output_dir: Path
    excel_report_path: Path
    source_file: Path
    split_files: list[Path]
    page_count: int


@dataclass
class PdfTextResult:
    text_path: Path
    excel_report_path: Path
    source_file: Path
    page_count: int
    char_count: int


@dataclass
class WordInfoResult:
    excel_report_path: Path
    rows: list[dict[str, object]]


class DocumentProcessor:
    PDF_EXTENSION = ".pdf"
    WORD_EXTENSIONS = {".docx"}

    def __init__(self, config: dict, logger: logging.Logger):
        self.config = config
        self.logger = logger
        self.output_dir = ensure_directory(config.get("project", {}).get("output_dir", "outputs"))

    def merge_pdfs(self, inputs: Iterable[str | Path] | str | Path) -> PdfMergeResult:
        pdf_files = self._collect_files(inputs, {self.PDF_EXTENSION})
        if len(pdf_files) < 2:
            raise DocumentProcessingError("PDF 合并至少需要选择 2 个 PDF 文件")

        PdfReader, PdfWriter = self._load_pypdf()
        writer = PdfWriter()
        rows: list[dict[str, object]] = []
        total_pages = 0
        for index, path in enumerate(pdf_files, start=1):
            try:
                reader = PdfReader(str(path))
                page_count = len(reader.pages)
                for page in reader.pages:
                    writer.add_page(page)
                total_pages += page_count
                rows.append(
                    {
                        "order": index,
                        "file_name": path.name,
                        "file_path": str(path.resolve()),
                        "page_count": page_count,
                        "status": "merged",
                    }
                )
            except Exception as exc:
                self.logger.exception("PDF 合并读取失败: %s", path)
                raise DocumentProcessingError(f"PDF 合并失败，无法读取 {path.name}: {exc}") from exc

        run_time = timestamp()
        output_pdf = self.output_dir / f"pdf_merged_{run_time}.pdf"
        try:
            with output_pdf.open("wb") as file:
                writer.write(file)
        except Exception as exc:
            self.logger.exception("PDF 合并写入失败: %s", output_pdf)
            raise DocumentProcessingError(f"PDF 合并结果写入失败: {exc}") from exc

        excel_report = self.output_dir / f"pdf_merge_report_{run_time}.xlsx"
        summary = pd.DataFrame(
            [
                {"item": "output_pdf", "value": str(output_pdf.resolve())},
                {"item": "file_count", "value": len(pdf_files)},
                {"item": "total_pages", "value": total_pages},
            ]
        )
        self._write_excel_report(excel_report, {"summary": summary, "files": pd.DataFrame(rows)})
        self.logger.info("PDF 合并完成: pdf=%s excel=%s", output_pdf, excel_report)
        return PdfMergeResult(output_pdf, excel_report, pdf_files, total_pages)

    def split_pdf(self, pdf_path: str | Path) -> PdfSplitResult:
        path = self._validate_file(pdf_path, {self.PDF_EXTENSION})
        PdfReader, PdfWriter = self._load_pypdf()
        try:
            reader = PdfReader(str(path))
            page_count = len(reader.pages)
        except Exception as exc:
            self.logger.exception("PDF 拆分读取失败: %s", path)
            raise DocumentProcessingError(f"PDF 拆分失败，无法读取 {path.name}: {exc}") from exc

        if page_count == 0:
            raise DocumentProcessingError("PDF 没有可拆分的页面")

        run_time = timestamp()
        output_dir = ensure_directory(self.output_dir / f"pdf_split_{path.stem}_{run_time}")
        rows: list[dict[str, object]] = []
        split_files: list[Path] = []
        for page_index, page in enumerate(reader.pages, start=1):
            writer = PdfWriter()
            writer.add_page(page)
            output_path = output_dir / f"{path.stem}_page_{page_index:03d}.pdf"
            try:
                with output_path.open("wb") as file:
                    writer.write(file)
            except Exception as exc:
                self.logger.exception("PDF 页面写入失败: %s", output_path)
                raise DocumentProcessingError(f"PDF 第 {page_index} 页写入失败: {exc}") from exc
            split_files.append(output_path)
            rows.append(
                {
                    "source_file": path.name,
                    "page": page_index,
                    "output_pdf": str(output_path.resolve()),
                    "status": "split",
                }
            )

        excel_report = self.output_dir / f"pdf_split_report_{path.stem}_{run_time}.xlsx"
        summary = pd.DataFrame(
            [
                {"item": "source_file", "value": str(path.resolve())},
                {"item": "page_count", "value": page_count},
                {"item": "output_dir", "value": str(output_dir.resolve())},
            ]
        )
        self._write_excel_report(excel_report, {"summary": summary, "pages": pd.DataFrame(rows)})
        self.logger.info("PDF 拆分完成: output_dir=%s excel=%s", output_dir, excel_report)
        return PdfSplitResult(output_dir, excel_report, path, split_files, page_count)

    def extract_pdf_text(self, pdf_path: str | Path) -> PdfTextResult:
        path = self._validate_file(pdf_path, {self.PDF_EXTENSION})
        PdfReader, _ = self._load_pypdf()
        try:
            reader = PdfReader(str(path))
        except Exception as exc:
            self.logger.exception("PDF 文本提取读取失败: %s", path)
            raise DocumentProcessingError(f"PDF 文本提取失败，无法读取 {path.name}: {exc}") from exc

        run_time = timestamp()
        text_path = self.output_dir / f"pdf_text_{path.stem}_{run_time}.txt"
        rows: list[dict[str, object]] = []
        text_parts: list[str] = []
        for page_index, page in enumerate(reader.pages, start=1):
            try:
                page_text = page.extract_text() or ""
            except Exception as exc:
                self.logger.warning("PDF 第 %s 页文本提取失败: %s", page_index, exc)
                page_text = ""
            text_parts.append(f"\n\n--- Page {page_index} ---\n\n{page_text}")
            rows.append(
                {
                    "source_file": path.name,
                    "page": page_index,
                    "char_count": len(page_text),
                    "has_text": bool(page_text.strip()),
                }
            )

        output_text = "".join(text_parts).strip()
        try:
            text_path.write_text(output_text, encoding="utf-8")
        except Exception as exc:
            self.logger.exception("PDF 文本写入失败: %s", text_path)
            raise DocumentProcessingError(f"PDF 文本结果写入失败: {exc}") from exc

        excel_report = self.output_dir / f"pdf_text_report_{path.stem}_{run_time}.xlsx"
        summary = pd.DataFrame(
            [
                {"item": "source_file", "value": str(path.resolve())},
                {"item": "page_count", "value": len(reader.pages)},
                {"item": "char_count", "value": len(output_text)},
                {"item": "text_path", "value": str(text_path.resolve())},
            ]
        )
        self._write_excel_report(excel_report, {"summary": summary, "pages": pd.DataFrame(rows)})
        self.logger.info("PDF 文本提取完成: text=%s excel=%s", text_path, excel_report)
        return PdfTextResult(text_path, excel_report, path, len(reader.pages), len(output_text))

    def analyze_word_documents(self, inputs: Iterable[str | Path] | str | Path) -> WordInfoResult:
        word_files = self._collect_files(inputs, self.WORD_EXTENSIONS)
        if not word_files:
            raise DocumentProcessingError("没有找到可分析的 .docx 文件")

        Document = self._load_python_docx()
        rows: list[dict[str, object]] = []
        for path in word_files:
            try:
                document = Document(str(path))
                paragraph_count = len(document.paragraphs)
                text_parts = [paragraph.text for paragraph in document.paragraphs]
                for table in document.tables:
                    for row in table.rows:
                        text_parts.extend(cell.text for cell in row.cells)
                full_text = "\n".join(text_parts)
                rows.append(
                    {
                        "file_name": path.name,
                        "file_path": str(path.resolve()),
                        "paragraph_count": paragraph_count,
                        "estimated_word_count": self._estimate_word_count(full_text),
                        "status": "success",
                        "message": "",
                    }
                )
            except Exception as exc:
                self.logger.warning("Word 基本信息提取失败: %s: %s", path, exc)
                rows.append(
                    {
                        "file_name": path.name,
                        "file_path": str(path.resolve()),
                        "paragraph_count": 0,
                        "estimated_word_count": 0,
                        "status": "failed",
                        "message": str(exc),
                    }
                )

        run_time = timestamp()
        excel_report = self.output_dir / f"word_info_report_{run_time}.xlsx"
        summary = pd.DataFrame(
            [
                {"item": "file_count", "value": len(word_files)},
                {"item": "success_count", "value": sum(1 for row in rows if row["status"] == "success")},
                {"item": "failed_count", "value": sum(1 for row in rows if row["status"] == "failed")},
            ]
        )
        self._write_excel_report(excel_report, {"summary": summary, "word_info": pd.DataFrame(rows)})
        self.logger.info("Word 信息提取完成: excel=%s", excel_report)
        return WordInfoResult(excel_report, rows)

    def _collect_files(self, inputs: Iterable[str | Path] | str | Path, extensions: set[str]) -> list[Path]:
        if isinstance(inputs, (str, Path)):
            input_paths = [Path(inputs)]
        else:
            input_paths = [Path(item) for item in inputs]

        files: list[Path] = []
        for path in input_paths:
            if path.is_dir():
                files.extend(
                    child
                    for child in sorted(path.iterdir())
                    if child.is_file() and child.suffix.lower() in extensions and not child.name.startswith("~$")
                )
            elif path.is_file() and path.suffix.lower() in extensions and not path.name.startswith("~$"):
                files.append(path)
            elif path.exists():
                self.logger.warning("跳过不支持的文档文件: %s", path)
            else:
                raise DocumentProcessingError(f"路径不存在: {path}")

        unique_files: list[Path] = []
        seen: set[Path] = set()
        for path in files:
            resolved = path.resolve()
            if resolved not in seen:
                seen.add(resolved)
                unique_files.append(path)
        return unique_files

    def _validate_file(self, raw_path: str | Path, extensions: set[str]) -> Path:
        path = Path(raw_path)
        if not path.exists() or not path.is_file():
            raise DocumentProcessingError(f"文件不存在: {path}")
        if path.suffix.lower() not in extensions:
            raise DocumentProcessingError(f"不支持的文件类型: {path.suffix}")
        return path

    @staticmethod
    def _estimate_word_count(text: str) -> int:
        tokens = re.findall(r"[\u4e00-\u9fff]|[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)*", text)
        return len(tokens)

    @staticmethod
    def _write_excel_report(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for sheet_name, data in sheets.items():
                safe_name = sheet_name[:31]
                data.to_excel(writer, sheet_name=safe_name, index=False)

    @staticmethod
    def _load_pypdf():
        try:
            from pypdf import PdfReader, PdfWriter
        except ImportError as exc:
            raise DocumentProcessingError("缺少 pypdf 依赖，请先运行 pip install -r requirements.txt") from exc
        return PdfReader, PdfWriter

    @staticmethod
    def _load_python_docx():
        try:
            from docx import Document
        except ImportError as exc:
            raise DocumentProcessingError("缺少 python-docx 依赖，请先运行 pip install -r requirements.txt") from exc
        return Document
