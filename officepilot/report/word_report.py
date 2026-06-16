from __future__ import annotations

import logging
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd

from officepilot.exceptions import ExcelAnalysisError
from officepilot.utils import ensure_directory, timestamp


class WordReportGenerator:
    """Generate a formal Word report without external services."""

    WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

    def __init__(self, output_dir: str | Path, logger: logging.Logger):
        self.output_dir = ensure_directory(output_dir)
        self.logger = logger

    def generate_excel_analysis_report(
        self,
        source_path: Path,
        data: pd.DataFrame,
        header_row: int,
        missing: pd.DataFrame,
        numeric_stats: pd.DataFrame,
        outlier_summary: pd.DataFrame,
        group_stats: pd.DataFrame,
        group_field: str | None,
        chart_paths: list[Path],
        excel_result_path: Path,
        markdown_report_path: Path,
    ) -> Path:
        output_path = self.output_dir / f"excel_analysis_{source_path.stem}_{timestamp()}.docx"
        image_paths = [path for path in chart_paths if path.exists() and path.suffix.lower() in {".png", ".jpg", ".jpeg"}]
        try:
            self._write_docx(
                output_path=output_path,
                source_path=source_path,
                data=data,
                header_row=header_row,
                missing=missing,
                numeric_stats=numeric_stats,
                outlier_summary=outlier_summary,
                group_stats=group_stats,
                group_field=group_field,
                image_paths=image_paths,
                excel_result_path=excel_result_path,
                markdown_report_path=markdown_report_path,
            )
        except Exception as exc:
            self.logger.exception("Word 报告生成失败: %s", output_path)
            raise ExcelAnalysisError(f"Word 报告生成失败: {exc}") from exc
        self.logger.info("Word 报告生成完成: %s", output_path)
        return output_path

    def _write_docx(
        self,
        output_path: Path,
        source_path: Path,
        data: pd.DataFrame,
        header_row: int,
        missing: pd.DataFrame,
        numeric_stats: pd.DataFrame,
        outlier_summary: pd.DataFrame,
        group_stats: pd.DataFrame,
        group_field: str | None,
        image_paths: list[Path],
        excel_result_path: Path,
        markdown_report_path: Path,
    ) -> None:
        document_xml = self._document_xml(
            source_path=source_path,
            data=data,
            header_row=header_row,
            missing=missing,
            numeric_stats=numeric_stats,
            outlier_summary=outlier_summary,
            group_stats=group_stats,
            group_field=group_field,
            image_paths=image_paths,
            excel_result_path=excel_result_path,
            markdown_report_path=markdown_report_path,
        )
        rels_xml = self._document_rels_xml(image_paths)
        content_types_xml = self._content_types_xml(image_paths)

        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as docx:
            docx.writestr("[Content_Types].xml", content_types_xml)
            docx.writestr("_rels/.rels", self._package_rels_xml())
            docx.writestr("word/document.xml", document_xml)
            docx.writestr("word/_rels/document.xml.rels", rels_xml)
            docx.writestr("word/styles.xml", self._styles_xml())
            for index, image_path in enumerate(image_paths, start=1):
                extension = image_path.suffix.lower().lstrip(".")
                docx.write(image_path, f"word/media/image{index}.{extension}")

    def _document_xml(
        self,
        source_path: Path,
        data: pd.DataFrame,
        header_row: int,
        missing: pd.DataFrame,
        numeric_stats: pd.DataFrame,
        outlier_summary: pd.DataFrame,
        group_stats: pd.DataFrame,
        group_field: str | None,
        image_paths: list[Path],
        excel_result_path: Path,
        markdown_report_path: Path,
    ) -> str:
        parts: list[str] = []
        parts.append(self._paragraph(f"Excel/CSV 数据分析报告：{source_path.name}", style="Title"))
        parts.append(
            self._paragraph(
                "本报告由 OfficePilot 自动生成，面向日常工作汇报与数据质量检查场景，汇总数据规模、字段结构、缺失值、数值统计、异常值、分组统计及自动图表结果。"
            )
        )

        parts.append(self._heading("一、基本信息", level=1))
        basic_info = pd.DataFrame(
            [
                {"项目": "源文件", "内容": str(source_path.resolve())},
                {"项目": "文件类型", "内容": source_path.suffix.lower()},
                {"项目": "表头位置", "内容": f"第 {header_row + 1} 行"},
                {"项目": "数据规模", "内容": f"{len(data)} 行 x {len(data.columns)} 列"},
                {"项目": "Excel 结果文件", "内容": str(excel_result_path.resolve())},
                {"项目": "Markdown 报告", "内容": str(markdown_report_path.resolve())},
            ]
        )
        parts.append(self._table(basic_info))

        parts.append(self._heading("二、字段列表", level=1))
        field_table = pd.DataFrame({"序号": range(1, len(data.columns) + 1), "字段名": list(data.columns)})
        parts.append(self._table(field_table))

        parts.append(self._heading("三、缺失值统计", level=1))
        parts.append(self._paragraph("以下统计用于识别字段完整性问题，可作为后续数据清洗与来源核查的依据。"))
        parts.append(self._table(missing.reset_index(names="字段").head(30)))

        parts.append(self._heading("四、数值描述性统计", level=1))
        if numeric_stats.empty:
            parts.append(self._paragraph("未发现可用于描述性统计的数值列。"))
        else:
            parts.append(self._paragraph("以下结果展示数值字段的样本量、均值、标准差、最小值、四分位数和最大值。"))
            parts.append(self._table(numeric_stats.round(4).reset_index(names="字段").head(30)))

        parts.append(self._heading("五、异常值检测", level=1))
        if outlier_summary.empty:
            parts.append(self._paragraph("未发现数值列，已跳过 IQR 异常值检测。"))
        else:
            total_outliers = int(outlier_summary.get("outlier_count", pd.Series(dtype=int)).sum())
            parts.append(
                self._paragraph(
                    f"本次采用 IQR 方法进行异常值检测。累计发现异常值记录 {total_outliers} 条，具体分布如下。"
                )
            )
            parts.append(self._table(outlier_summary.round(4).head(30)))

        parts.append(self._heading("六、分组统计", level=1))
        field = (group_field or "").strip()
        if not field:
            parts.append(self._paragraph("用户未指定分组字段，本次报告未生成分组统计结果。"))
        elif group_stats.empty:
            parts.append(self._paragraph(f"已指定分组字段“{field}”，但未生成可展示的分组统计结果。"))
        else:
            parts.append(self._paragraph(f"以下结果按字段“{field}”分组，对数值列计算 sum、mean 和 count。"))
            parts.append(self._table(group_stats.round(4).head(30)))

        parts.append(self._heading("七、自动图表", level=1))
        if not image_paths:
            parts.append(self._paragraph("本次分析未生成可插入 Word 报告的图表。"))
        else:
            parts.append(self._paragraph("以下图表由系统根据缺失值和数值字段自动生成，用于辅助识别数据分布与相关性特征。"))
            for index, image_path in enumerate(image_paths, start=1):
                parts.append(self._paragraph(f"图 {index}：{image_path.name}", style="Caption"))
                parts.append(self._image(index))

        body = "".join(parts)
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{self.WORD_NS}" xmlns:r="{self.REL_NS}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    {body}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>'''

    def _paragraph(self, text: object, style: str | None = None) -> str:
        style_xml = f'<w:pPr><w:pStyle w:val="{escape(style)}"/></w:pPr>' if style else ""
        return f"<w:p>{style_xml}<w:r><w:t>{escape(str(text))}</w:t></w:r></w:p>"

    def _heading(self, text: str, level: int = 1) -> str:
        style = "Heading1" if level == 1 else "Heading2"
        return self._paragraph(text, style=style)

    def _table(self, data: pd.DataFrame) -> str:
        if data.empty:
            return self._paragraph("无可展示数据。")
        max_rows = min(len(data), 30)
        display = data.head(max_rows).copy()
        table_parts = [
            '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
        ]
        table_parts.append("<w:tr>")
        for column in display.columns:
            table_parts.append(self._cell(column, bold=True))
        table_parts.append("</w:tr>")
        for _, row in display.iterrows():
            table_parts.append("<w:tr>")
            for column in display.columns:
                table_parts.append(self._cell(self._format_cell(row[column])))
            table_parts.append("</w:tr>")
        table_parts.append("</w:tbl>")
        if len(data) > max_rows:
            table_parts.append(self._paragraph(f"注：表格仅展示前 {max_rows} 行，完整结果请查看 Excel 分析结果文件。", style="Caption"))
        return "".join(table_parts)

    def _cell(self, value: object, bold: bool = False) -> str:
        bold_xml = "<w:b/>" if bold else ""
        return (
            "<w:tc><w:tcPr><w:tcW w:w=\"2400\" w:type=\"dxa\"/></w:tcPr>"
            f"<w:p><w:r><w:rPr>{bold_xml}</w:rPr><w:t>{escape(str(value))}</w:t></w:r></w:p></w:tc>"
        )

    @staticmethod
    def _format_cell(value: object) -> str:
        if pd.isna(value):
            return ""
        if isinstance(value, float):
            return f"{value:.4f}".rstrip("0").rstrip(".")
        return str(value)

    def _image(self, index: int) -> str:
        # 6.0 x 3.7 inches in EMUs.
        cx = 5486400
        cy = 3383280
        rel_id = f"rIdImage{index}"
        return f'''
<w:p>
  <w:r>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="{cx}" cy="{cy}"/>
        <wp:docPr id="{index}" name="Chart {index}"/>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr>
                <pic:cNvPr id="{index}" name="Chart {index}"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="{rel_id}"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>
</w:p>'''

    @staticmethod
    def _content_types_xml(image_paths: list[Path]) -> str:
        defaults = {
            "rels": "application/vnd.openxmlformats-package.relationships+xml",
            "xml": "application/xml",
        }
        for image_path in image_paths:
            extension = image_path.suffix.lower().lstrip(".")
            if extension in {"jpg", "jpeg"}:
                defaults[extension] = "image/jpeg"
            elif extension == "png":
                defaults[extension] = "image/png"
        default_xml = "".join(
            f'<Default Extension="{escape(ext)}" ContentType="{escape(content_type)}"/>'
            for ext, content_type in defaults.items()
        )
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  {default_xml}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>'''

    @staticmethod
    def _package_rels_xml() -> str:
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''

    def _document_rels_xml(self, image_paths: list[Path]) -> str:
        relationships = [
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        ]
        for index, image_path in enumerate(image_paths, start=1):
            extension = image_path.suffix.lower().lstrip(".")
            relationships.append(
                f'<Relationship Id="rIdImage{index}" Type="{self.IMAGE_REL}" Target="media/image{index}.{escape(extension)}"/>'
            )
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {"".join(relationships)}
</Relationships>'''

    @staticmethod
    def _styles_xml() -> str:
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/><w:rFonts w:ascii="Arial" w:eastAsia="Microsoft YaHei" w:hAnsi="Arial"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:after="240"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:rFonts w:ascii="Arial" w:eastAsia="Microsoft YaHei" w:hAnsi="Arial"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:before="300" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/><w:rFonts w:ascii="Arial" w:eastAsia="Microsoft YaHei" w:hAnsi="Arial"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Caption">
    <w:name w:val="Caption"/>
    <w:qFormat/>
    <w:rPr><w:i/><w:color w:val="666666"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>
  </w:style>
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:color="BFBFBF"/><w:bottom w:val="single" w:sz="4" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideH w:val="single" w:sz="4" w:color="D9D9D9"/><w:insideV w:val="single" w:sz="4" w:color="D9D9D9"/></w:tblBorders></w:tblPr>
  </w:style>
</w:styles>'''
