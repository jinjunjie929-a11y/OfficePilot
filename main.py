from __future__ import annotations

import logging

from officepilot.automation.file_manager import FileAutomation
from officepilot.config import load_config
from officepilot.excel.analyzer import ExcelAnalyzer
from officepilot.exceptions import OfficePilotError
from officepilot.logger import setup_logger
from officepilot.utils import resolve_existing_path


def ask_yes_no(prompt: str, default: bool = False) -> bool:
    suffix = "Y/n" if default else "y/N"
    answer = input(f"{prompt} ({suffix}): ").strip().lower()
    if not answer:
        return default
    return answer in {"y", "yes", "是", "是的", "确定", "1"}


def print_menu() -> None:
    print("\n========== OfficePilot ==========")
    print("个人办公自动化与 Excel 数据分析工具箱")
    print("1. 批量重命名文件")
    print("2. 按文件类型自动分类文件")
    print("3. 查找重复文件")
    print("4. Excel 数据分析并导出 Markdown 报告")
    print("5. 退出")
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
        print(f"检测到 {conflict_count} 个重名冲突，执行时会自动跳过这些文件。")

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
    excel_path = resolve_existing_path(input("请输入 Excel 文件路径: "), "file")
    sheet_name = input("请输入工作表名称或序号（默认第 1 个工作表）: ").strip()
    sheet: str | int | None
    if sheet_name == "":
        sheet = 0
    elif sheet_name.isdigit():
        sheet = max(int(sheet_name) - 1, 0)
    else:
        sheet = sheet_name

    result = excel_tool.analyze(excel_path, sheet)
    print("完成：Excel 数据分析")
    print(f"数据规模：{result.rows} 行 x {result.columns} 列")
    print(f"表头位置：第 {result.header_row} 行")
    print(f"Markdown 报告：{result.report_path.resolve()}")
    if result.chart_paths:
        print("图表文件：")
        for chart_path in result.chart_paths:
            print(f"- {chart_path.resolve()}")


def main() -> None:
    config = load_config()
    logger = setup_logger(config)
    file_tool = FileAutomation(config, logger)
    excel_tool = ExcelAnalyzer(config, logger)

    actions = {
        "1": handle_batch_rename,
        "2": handle_classify,
        "3": handle_duplicates,
        "4": handle_excel_analysis,
    }

    while True:
        print_menu()
        choice = input("请选择功能编号: ").strip()

        if choice == "5":
            print("已退出 OfficePilot。")
            break

        action = actions.get(choice)
        if action is None:
            print("无效选择，请输入 1-5。")
            continue

        try:
            if choice == "4":
                action(excel_tool)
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
