from __future__ import annotations

import logging
from pathlib import Path

from officepilot.automation.file_manager import FileAutomation
from officepilot.config import load_config
from officepilot.document.processor import DocumentProcessor
from officepilot.excel.analyzer import ExcelAnalyzer
from officepilot.exceptions import OfficePilotError
from officepilot.logger import setup_logger
from officepilot.utils import resolve_existing_path


def ask_yes_no(prompt: str, default: bool = False) -> bool:
    suffix = "Y/n" if default else "y/N"
    answer = input(f"{prompt} ({suffix}): ").strip().lower()
    if not answer:
        return default
    return answer in {"y", "yes", "是", "好的", "确定", "1"}


def print_menu() -> None:
    print("\n========== OfficePilot ==========")
    print("个人办公自动化、Excel/CSV 分析与 Word/PDF 文档处理工具箱")
    print("1. 批量重命名文件")
    print("2. 按文件类型自动分类文件")
    print("3. 查找重复文件")
    print("4. Excel/CSV 数据分析并导出报告")
    print("5. 批量合并 Excel/CSV 文件")
    print("6. Word/PDF 文档处理")
    print("7. 退出")
    print("=================================")


def handle_batch_rename(file_tool: FileAutomation) -> None:
    folder = resolve_existing_path(input("请输入要重命名的文件夹路径: "), "directory")
    prefix = input("请输入新文件名前缀（默认 file）: ").strip() or "file"
    preview = file_tool.batch_rename(folder, prefix, dry_run=True)
    conflict_count = sum(1 for row in preview.rows if row.get("status") == "conflict")

    print("已生成 dry-run 预览，不会修改任何文件。")
    print(f"预览记录：{preview.report_path.resolve()}")
    print("前 10 条重命名计划：")
    for row in preview.rows[:10]:
        message_text = row.get("message", "")
        message = f" - {message_text}" if message_text else ""
        print(
            f"- [{row.get('status', '')}] "
            f"{row.get('original_path', '')} -> {row.get('new_path', '')}{message}"
        )
    if conflict_count:
        print(f"检测到 {conflict_count} 个重命名冲突，执行时会自动跳过这些文件。")

    if not ask_yes_no("是否按以上预览执行重命名", default=False):
        print("已取消实际重命名。")
        return

    result = file_tool.batch_rename(folder, prefix, dry_run=False)
    renamed_count = sum(1 for row in result.rows if row.get("status") == "renamed")
    skipped_count = sum(1 for row in result.rows if row.get("status") in {"conflict", "unchanged"})
    print(f"完成：{result.title}，已重命名 {renamed_count} 个，跳过 {skipped_count} 个。")
    print(f"操作记录：{result.report_path.resolve()}")


def handle_classify(file_tool: FileAutomation) -> None:
    folder = resolve_existing_path(input("请输入要分类的文件夹路径: "), "directory")
    mode = input("请选择分类方式 copy/move（默认 copy）: ").strip().lower() or "copy"
    if mode not in {"copy", "move"}:
        print("分类方式无效，只允许输入 copy 或 move。")
        return
    result = file_tool.classify_by_type(folder, mode)
    print(f"完成：{result.title}")
    print(f"操作记录：{result.report_path.resolve()}")


def handle_duplicates(file_tool: FileAutomation) -> None:
    folder = resolve_existing_path(input("请输入要扫描的文件夹路径: "), "directory")
    large_files = file_tool.find_large_files(folder)
    skip_large_files = False
    if large_files:
        print(f"检测到 {len(large_files)} 个大文件（阈值 {file_tool.large_file_warning_mb} MB），扫描可能较慢。")
        for path in large_files[:5]:
            try:
                size_mb = path.stat().st_size / 1024 / 1024
                print(f"- {path} ({size_mb:.2f} MB)")
            except OSError as exc:
                print(f"- {path} (无法读取文件大小：{exc})")
        skip_large_files = not ask_yes_no("是否继续扫描这些大文件", default=False)

    result = file_tool.find_duplicates(folder, skip_large_files=skip_large_files)
    print(f"完成：{result.title}")
    print(f"扫描报告：{result.report_path.resolve()}")


def handle_excel_analysis(excel_tool: ExcelAnalyzer) -> None:
    excel_path = resolve_existing_path(input("请输入 Excel/CSV 文件路径: "), "file")
    sheet_name = input("请输入工作表名称或序号（CSV 可直接回车，默认第 1 个工作表）: ").strip()
    group_field = input("请输入分组字段（可选，例如 Region 或 Product，直接回车跳过）: ").strip()
    generate_word_report = ask_yes_no("是否生成 Word 报告", default=False)
    sheet: str | int | None
    if sheet_name == "":
        sheet = 0
    elif sheet_name.isdigit():
        sheet = max(int(sheet_name) - 1, 0)
    else:
        sheet = sheet_name

    result = excel_tool.analyze(
        excel_path,
        sheet,
        group_field=group_field or None,
        generate_word_report=generate_word_report,
    )
    print("完成：Excel/CSV 数据分析")
    print(f"数据规模：{result.rows} 行 x {result.columns} 列")
    print(f"表头位置：第 {result.header_row} 行")
    print(f"Markdown 报告：{result.report_path.resolve()}")
    print(f"Excel 分析结果：{result.excel_result_path.resolve()}")
    if result.word_report_path:
        print(f"Word 报告：{result.word_report_path.resolve()}")
    if result.chart_paths:
        print("图表文件：")
        for chart_path in result.chart_paths:
            print(f"- {chart_path.resolve()}")


def handle_merge_files(excel_tool: ExcelAnalyzer) -> None:
    folder = resolve_existing_path(input("请输入要批量合并的文件夹路径: "), "directory")
    result = excel_tool.merge_files(folder)
    print("完成：批量合并 Excel/CSV 文件")
    print(f"合并文件数：{len(result.source_files)}")
    print(f"合并结果规模：{result.rows} 行 x {result.columns} 列")
    print(f"合并 Excel：{result.merged_excel_path.resolve()}")
    print(f"合并 Markdown 报告：{result.report_path.resolve()}")


def _parse_many_paths(raw_value: str) -> list[Path]:
    return [Path(item.strip().strip('"').strip("'")) for item in raw_value.split(";") if item.strip()]


def handle_documents(document_tool: DocumentProcessor) -> None:
    print("\n------ Word/PDF 文档处理 ------")
    print("1. PDF 合并")
    print("2. PDF 拆分")
    print("3. PDF 提取文本")
    print("4. Word 基本信息提取")
    print("5. 返回主菜单")
    choice = input("请选择文档处理功能编号: ").strip()

    if choice == "1":
        raw_paths = input("请输入 PDF 文件夹路径，或多个 PDF 文件路径（用英文分号 ; 分隔）: ").strip()
        inputs = _parse_many_paths(raw_paths)
        if len(inputs) == 1 and inputs[0].is_dir():
            target = inputs[0]
        else:
            target = inputs
        result = document_tool.merge_pdfs(target)
        print("完成：PDF 合并")
        print(f"合并 PDF：{result.merged_pdf_path.resolve()}")
        print(f"Excel 结果：{result.excel_report_path.resolve()}")
        print(f"来源文件数：{len(result.source_files)}，总页数：{result.page_count}")
    elif choice == "2":
        pdf_path = resolve_existing_path(input("请输入要拆分的 PDF 文件路径: "), "file")
        result = document_tool.split_pdf(pdf_path)
        print("完成：PDF 拆分")
        print(f"输出目录：{result.output_dir.resolve()}")
        print(f"Excel 结果：{result.excel_report_path.resolve()}")
        print(f"拆分页数：{result.page_count}")
    elif choice == "3":
        pdf_path = resolve_existing_path(input("请输入要提取文本的 PDF 文件路径: "), "file")
        result = document_tool.extract_pdf_text(pdf_path)
        print("完成：PDF 文本提取")
        print(f"文本文件：{result.text_path.resolve()}")
        print(f"Excel 结果：{result.excel_report_path.resolve()}")
        print(f"页数：{result.page_count}，字符数：{result.char_count}")
    elif choice == "4":
        raw_paths = input("请输入 Word 文件夹路径，或多个 .docx 文件路径（用英文分号 ; 分隔）: ").strip()
        inputs = _parse_many_paths(raw_paths)
        if len(inputs) == 1 and inputs[0].is_dir():
            target = inputs[0]
        else:
            target = inputs
        result = document_tool.analyze_word_documents(target)
        print("完成：Word 基本信息提取")
        print(f"Excel 结果：{result.excel_report_path.resolve()}")
        print(f"记录数：{len(result.rows)}")
    elif choice == "5":
        return
    else:
        print("无效选择，请输入 1-5。")


def main() -> None:
    config = load_config()
    logger = setup_logger(config)
    file_tool = FileAutomation(config, logger)
    excel_tool = ExcelAnalyzer(config, logger)
    document_tool = DocumentProcessor(config, logger)

    actions = {
        "1": handle_batch_rename,
        "2": handle_classify,
        "3": handle_duplicates,
        "4": handle_excel_analysis,
        "5": handle_merge_files,
        "6": handle_documents,
    }

    while True:
        print_menu()
        choice = input("请选择功能编号: ").strip()

        if choice == "7":
            print("已退出 OfficePilot。")
            break

        action = actions.get(choice)
        if action is None:
            print("无效选择，请输入 1-7。")
            continue

        try:
            if choice in {"4", "5"}:
                action(excel_tool)
            elif choice == "6":
                action(document_tool)
            else:
                action(file_tool)
        except (OfficePilotError, FileNotFoundError, ValueError) as exc:
            logger.warning("操作未完成: %s", exc)
            print(f"操作未完成：{exc}")
        except KeyboardInterrupt:
            print("\n用户中断操作。")
            break
        except Exception as exc:
            logger.exception("发生未预期错误")
            print(f"发生未预期错误：{exc}")


if __name__ == "__main__":
    logging.captureWarnings(True)
    main()
