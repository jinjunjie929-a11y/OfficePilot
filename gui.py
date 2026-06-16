from __future__ import annotations

import logging
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from officepilot.automation.file_manager import FileAutomation
from officepilot.config import load_config
from officepilot.document.processor import DocumentProcessor
from officepilot.excel.analyzer import ExcelAnalyzer
from officepilot.exceptions import OfficePilotError
from officepilot.logger import setup_logger


class OfficePilotGUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("OfficePilot")
        self.geometry("980x720")
        self.minsize(880, 640)

        self.config_data = load_config()
        self.logger = setup_logger(self.config_data)
        self.file_tool = FileAutomation(self.config_data, self.logger)
        self.excel_tool = ExcelAnalyzer(self.config_data, self.logger)
        self.document_tool = DocumentProcessor(self.config_data, self.logger)
        self.message_queue: queue.Queue[tuple[str, str, tk.Text]] = queue.Queue()

        self.folder_var = tk.StringVar()
        self.rename_prefix_var = tk.StringVar(value="file")
        self.classify_mode_var = tk.StringVar(value="copy")
        self.excel_file_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.group_field_var = tk.StringVar()
        self.word_report_var = tk.BooleanVar(value=False)
        self.document_path_var = tk.StringVar()
        self.document_targets: list[Path] = []
        self.status_var = tk.StringVar(value="就绪")

        self._build_ui()
        self._center_window()
        self.after(100, self._process_queue)

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding=12)
        container.pack(fill=tk.BOTH, expand=True)

        notebook = ttk.Notebook(container)
        notebook.pack(fill=tk.BOTH, expand=True)

        automation_tab = ttk.Frame(notebook, padding=12)
        excel_tab = ttk.Frame(notebook, padding=12)
        document_tab = ttk.Frame(notebook, padding=12)
        notebook.add(automation_tab, text="办公自动化")
        notebook.add(excel_tab, text="Excel/CSV 数据分析")
        notebook.add(document_tab, text="文档处理")

        self._build_automation_tab(automation_tab)
        self._build_excel_tab(excel_tab)
        self._build_document_tab(document_tab)

        status_bar = ttk.Label(container, textvariable=self.status_var, anchor=tk.W)
        status_bar.pack(fill=tk.X, pady=(8, 0))

    def _build_automation_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(5, weight=1)

        ttk.Label(parent, text="文件夹路径").grid(row=0, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.folder_var).grid(row=0, column=1, sticky=tk.EW, padx=8, pady=4)
        ttk.Button(parent, text="选择文件夹", command=self._choose_folder).grid(row=0, column=2, pady=4)

        ttk.Label(parent, text="重命名前缀").grid(row=1, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.rename_prefix_var, width=24).grid(row=1, column=1, sticky=tk.W, padx=8, pady=4)

        rename_frame = ttk.Frame(parent)
        rename_frame.grid(row=2, column=0, columnspan=3, sticky=tk.W, pady=6)
        ttk.Button(rename_frame, text="重命名预览", command=self._preview_rename).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(rename_frame, text="执行重命名", command=self._run_rename).pack(side=tk.LEFT)

        classify_frame = ttk.Frame(parent)
        classify_frame.grid(row=3, column=0, columnspan=3, sticky=tk.W, pady=6)
        ttk.Label(classify_frame, text="分类模式").pack(side=tk.LEFT)
        ttk.Radiobutton(classify_frame, text="复制", variable=self.classify_mode_var, value="copy").pack(
            side=tk.LEFT, padx=8
        )
        ttk.Radiobutton(classify_frame, text="移动", variable=self.classify_mode_var, value="move").pack(
            side=tk.LEFT, padx=8
        )
        ttk.Button(classify_frame, text="文件分类", command=self._classify_files).pack(side=tk.LEFT, padx=(16, 8))
        ttk.Button(classify_frame, text="查找重复文件", command=self._find_duplicates).pack(side=tk.LEFT)

        output_tools = ttk.Frame(parent)
        output_tools.grid(row=4, column=0, columnspan=3, sticky=tk.W, pady=(8, 0))
        ttk.Button(output_tools, text="清空输出", command=lambda: self._clear_output(self.automation_output)).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(output_tools, text="打开 outputs 文件夹", command=self._open_outputs_folder).pack(side=tk.LEFT)

        self.automation_output = self._create_output_box(parent)
        self.automation_output.grid(row=5, column=0, columnspan=3, sticky=tk.NSEW, pady=(8, 0))

    def _build_excel_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(6, weight=1)

        ttk.Label(parent, text="Excel/CSV 文件").grid(row=0, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.excel_file_var).grid(row=0, column=1, sticky=tk.EW, padx=8, pady=4)
        ttk.Button(parent, text="选择文件", command=self._choose_excel_file).grid(row=0, column=2, pady=4)

        ttk.Label(parent, text="工作表名称或序号").grid(row=1, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.sheet_var, width=24).grid(row=1, column=1, sticky=tk.W, padx=8, pady=4)

        ttk.Label(parent, text="分组字段").grid(row=2, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.group_field_var, width=24).grid(row=2, column=1, sticky=tk.W, padx=8, pady=4)

        ttk.Checkbutton(parent, text="生成 Word 报告", variable=self.word_report_var).grid(
            row=3, column=1, sticky=tk.W, padx=8, pady=4
        )

        action_frame = ttk.Frame(parent)
        action_frame.grid(row=4, column=0, columnspan=3, sticky=tk.W, pady=8)
        ttk.Button(action_frame, text="一键分析", command=self._analyze_excel).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="批量合并", command=self._merge_excel_files).pack(side=tk.LEFT)

        output_tools = ttk.Frame(parent)
        output_tools.grid(row=5, column=0, columnspan=3, sticky=tk.W, pady=(8, 0))
        ttk.Button(output_tools, text="清空输出", command=lambda: self._clear_output(self.excel_output)).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(output_tools, text="打开 outputs 文件夹", command=self._open_outputs_folder).pack(side=tk.LEFT)

        self.excel_output = self._create_output_box(parent)
        self.excel_output.grid(row=6, column=0, columnspan=3, sticky=tk.NSEW, pady=(8, 0))

    def _build_document_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(4, weight=1)

        ttk.Label(parent, text="文件夹或多个文件").grid(row=0, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.document_path_var).grid(row=0, column=1, sticky=tk.EW, padx=8, pady=4)
        button_frame = ttk.Frame(parent)
        button_frame.grid(row=0, column=2, sticky=tk.E, pady=4)
        ttk.Button(button_frame, text="选择文件夹", command=self._choose_document_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(button_frame, text="选择多个文件", command=self._choose_document_files).pack(side=tk.LEFT)

        action_frame = ttk.Frame(parent)
        action_frame.grid(row=1, column=0, columnspan=3, sticky=tk.W, pady=8)
        ttk.Button(action_frame, text="PDF 合并", command=self._merge_pdfs).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="PDF 拆分", command=self._split_pdfs).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="PDF 提取文本", command=self._extract_pdf_text).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(action_frame, text="Word 信息提取", command=self._analyze_word_docs).pack(side=tk.LEFT)

        hint = ttk.Label(parent, text="提示：PDF 合并至少需要 2 个 PDF；PDF 拆分和文本提取会处理当前选择中的所有 PDF。")
        hint.grid(row=2, column=0, columnspan=3, sticky=tk.W, pady=(0, 8))

        output_tools = ttk.Frame(parent)
        output_tools.grid(row=3, column=0, columnspan=3, sticky=tk.W, pady=(8, 0))
        ttk.Button(output_tools, text="清空输出", command=lambda: self._clear_output(self.document_output)).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(output_tools, text="打开 outputs 文件夹", command=self._open_outputs_folder).pack(side=tk.LEFT)

        self.document_output = self._create_output_box(parent)
        self.document_output.grid(row=4, column=0, columnspan=3, sticky=tk.NSEW, pady=(8, 0))

    @staticmethod
    def _create_output_box(parent: ttk.Frame) -> tk.Text:
        output = tk.Text(parent, height=16, wrap=tk.WORD)
        output.configure(state=tk.DISABLED)
        return output

    def _choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择文件夹")
        if folder:
            self.folder_var.set(folder)

    def _choose_excel_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="选择 Excel/CSV 文件",
            filetypes=[
                ("Excel/CSV 文件", "*.xlsx *.xls *.xlsm *.csv"),
                ("Excel 文件", "*.xlsx *.xls *.xlsm"),
                ("CSV 文件", "*.csv"),
                ("所有文件", "*.*"),
            ],
        )
        if file_path:
            self.excel_file_var.set(file_path)

    def _choose_document_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择文档文件夹")
        if folder:
            path = Path(folder)
            self.document_targets = [path]
            self.document_path_var.set(str(path))

    def _choose_document_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="选择 Word/PDF 文件",
            filetypes=[
                ("Word/PDF 文件", "*.pdf *.docx"),
                ("PDF 文件", "*.pdf"),
                ("Word 文件", "*.docx"),
                ("所有文件", "*.*"),
            ],
        )
        if files:
            self.document_targets = [Path(file) for file in files]
            self.document_path_var.set("; ".join(str(path) for path in self.document_targets))

    def _preview_rename(self) -> None:
        folder = self._get_required_path(self.folder_var, "请选择需要重命名的文件夹。")
        if folder is None:
            return
        prefix = self.rename_prefix_var.get().strip() or "file"

        def task() -> str:
            result = self.file_tool.batch_rename(folder, prefix, dry_run=True)
            lines = [
                "重命名预览完成，不会修改任何文件。",
                "生成文件：",
                f"- 预览报告：{result.report_path.resolve()}",
                "",
                "前 10 条计划：",
            ]
            for row in result.rows[:10]:
                lines.append(
                    f"- [{row.get('status', '')}] "
                    f"{row.get('original_path', '')} -> {row.get('new_path', '')} "
                    f"{row.get('message', '')}".rstrip()
                )
            return "\n".join(lines)

        self._run_task("正在生成重命名预览...", task, self.automation_output)

    def _run_rename(self) -> None:
        folder = self._get_required_path(self.folder_var, "请选择需要重命名的文件夹。")
        if folder is None:
            return
        if not messagebox.askyesno("确认重命名", "执行重命名会修改文件名，是否继续？"):
            return
        prefix = self.rename_prefix_var.get().strip() or "file"

        def task() -> str:
            result = self.file_tool.batch_rename(folder, prefix, dry_run=False)
            renamed_count = sum(1 for row in result.rows if row.get("status") == "renamed")
            skipped_count = sum(1 for row in result.rows if row.get("status") in {"conflict", "unchanged"})
            return (
                f"批量重命名完成。\n"
                f"已重命名：{renamed_count}\n"
                f"已跳过：{skipped_count}\n"
                f"生成文件：\n"
                f"- 操作报告：{result.report_path.resolve()}"
            )

        self._run_task("正在执行批量重命名...", task, self.automation_output)

    def _classify_files(self) -> None:
        folder = self._get_required_path(self.folder_var, "请选择需要分类的文件夹。")
        if folder is None:
            return
        mode = self.classify_mode_var.get().strip().lower() or "copy"
        if mode not in {"copy", "move"}:
            messagebox.showerror("输入错误", "分类模式只允许 copy 或 move。")
            return

        def task() -> str:
            result = self.file_tool.classify_by_type(folder, mode)
            success_count = sum(1 for row in result.rows if row.get("status") == "success")
            failed_count = sum(1 for row in result.rows if row.get("status") == "failed")
            return (
                f"文件分类完成。\n"
                f"模式：{mode}\n"
                f"成功：{success_count}\n"
                f"失败：{failed_count}\n"
                f"生成文件：\n"
                f"- 操作报告：{result.report_path.resolve()}"
            )

        self._run_task("正在分类文件...", task, self.automation_output)

    def _find_duplicates(self) -> None:
        folder = self._get_required_path(self.folder_var, "请选择需要扫描的文件夹。")
        if folder is None:
            return

        def task() -> str:
            large_files = self.file_tool.find_large_files(folder)
            result = self.file_tool.find_duplicates(folder, skip_large_files=False)
            duplicate_count = sum(1 for row in result.rows if row.get("duplicate_group"))
            lines = [
                "重复文件扫描完成。",
                f"大文件提示数量：{len(large_files)}",
                f"重复文件记录数：{duplicate_count}",
                "生成文件：",
                f"- 扫描报告：{result.report_path.resolve()}",
            ]
            if large_files:
                lines.append("")
                lines.append(f"提示：存在超过 {self.file_tool.large_file_warning_mb} MB 的文件，扫描可能较慢。")
            return "\n".join(lines)

        self._run_task("正在扫描重复文件...", task, self.automation_output)

    def _analyze_excel(self) -> None:
        excel_path = self._get_required_path(self.excel_file_var, "请选择需要分析的 Excel/CSV 文件。")
        if excel_path is None:
            return
        sheet = self._parse_sheet_value(self.sheet_var.get())
        group_field = self.group_field_var.get().strip() or None
        generate_word_report = self.word_report_var.get()

        def task() -> str:
            result = self.excel_tool.analyze(
                excel_path,
                sheet,
                group_field=group_field,
                generate_word_report=generate_word_report,
            )
            chart_lines = "\n".join(f"- {path.resolve()}" for path in result.chart_paths) or "- 未生成图表"
            word_line = (
                f"- Word 报告：{result.word_report_path.resolve()}\n"
                if result.word_report_path
                else ""
            )
            return (
                f"Excel/CSV 分析完成。\n"
                f"数据规模：{result.rows} 行 x {result.columns} 列\n"
                f"表头位置：第 {result.header_row} 行\n"
                f"生成文件：\n"
                f"- Markdown 报告：{result.report_path.resolve()}\n"
                f"- Excel 分析结果：{result.excel_result_path.resolve()}\n"
                f"{word_line}"
                f"图表数量：{len(result.chart_paths)}\n"
                f"图表文件：\n"
                f"{chart_lines}"
            )

        self._run_task("正在分析 Excel/CSV 文件...", task, self.excel_output)

    def _merge_excel_files(self) -> None:
        folder = filedialog.askdirectory(title="选择需要批量合并的文件夹")
        if not folder:
            return
        folder_path = Path(folder)

        def task() -> str:
            result = self.excel_tool.merge_files(folder_path)
            return (
                f"Excel/CSV 批量合并完成。\n"
                f"合并文件数：{len(result.source_files)}\n"
                f"合并结果规模：{result.rows} 行 x {result.columns} 列\n"
                f"生成文件：\n"
                f"- 合并 Excel：{result.merged_excel_path.resolve()}\n"
                f"- Markdown 合并报告：{result.report_path.resolve()}"
            )

        self._run_task("正在批量合并 Excel/CSV 文件...", task, self.excel_output)

    def _merge_pdfs(self) -> None:
        targets = self._get_document_targets()
        if not targets:
            return

        def task() -> str:
            result = self.document_tool.merge_pdfs(targets)
            return (
                f"PDF 合并完成。\n"
                f"来源文件数：{len(result.source_files)}\n"
                f"总页数：{result.page_count}\n"
                f"生成文件：\n"
                f"- 合并 PDF：{result.merged_pdf_path.resolve()}\n"
                f"- Excel 结果：{result.excel_report_path.resolve()}"
            )

        self._run_task("正在合并 PDF...", task, self.document_output)

    def _split_pdfs(self) -> None:
        targets = self._get_document_targets()
        if not targets:
            return

        def task() -> str:
            pdfs = self.document_tool._collect_files(targets, {".pdf"})
            if not pdfs:
                raise ValueError("当前选择中没有 PDF 文件")
            lines = ["PDF 拆分完成。", f"处理文件数：{len(pdfs)}", "生成文件："]
            for pdf_path in pdfs:
                result = self.document_tool.split_pdf(pdf_path)
                lines.append(f"- {pdf_path.name}: 输出目录 {result.output_dir.resolve()}")
                lines.append(f"  Excel 结果：{result.excel_report_path.resolve()}")
            return "\n".join(lines)

        self._run_task("正在拆分 PDF...", task, self.document_output)

    def _extract_pdf_text(self) -> None:
        targets = self._get_document_targets()
        if not targets:
            return

        def task() -> str:
            pdfs = self.document_tool._collect_files(targets, {".pdf"})
            if not pdfs:
                raise ValueError("当前选择中没有 PDF 文件")
            lines = ["PDF 文本提取完成。", f"处理文件数：{len(pdfs)}", "生成文件："]
            for pdf_path in pdfs:
                result = self.document_tool.extract_pdf_text(pdf_path)
                lines.append(f"- {pdf_path.name}: 文本 {result.text_path.resolve()}")
                lines.append(f"  Excel 结果：{result.excel_report_path.resolve()}")
            return "\n".join(lines)

        self._run_task("正在提取 PDF 文本...", task, self.document_output)

    def _analyze_word_docs(self) -> None:
        targets = self._get_document_targets()
        if not targets:
            return

        def task() -> str:
            result = self.document_tool.analyze_word_documents(targets)
            success_count = sum(1 for row in result.rows if row.get("status") == "success")
            failed_count = sum(1 for row in result.rows if row.get("status") == "failed")
            return (
                f"Word 基本信息提取完成。\n"
                f"记录数：{len(result.rows)}\n"
                f"成功：{success_count}\n"
                f"失败：{failed_count}\n"
                f"生成文件：\n"
                f"- Excel 结果：{result.excel_report_path.resolve()}"
            )

        self._run_task("正在提取 Word 基本信息...", task, self.document_output)

    def _get_required_path(self, variable: tk.StringVar, error_message: str) -> Path | None:
        raw_path = variable.get().strip().strip('"').strip("'").strip("“”").strip("‘’")
        if not raw_path:
            messagebox.showerror("输入错误", error_message)
            return None
        return Path(raw_path)

    def _get_document_targets(self) -> list[Path] | None:
        if self.document_targets:
            return self.document_targets
        raw_value = self.document_path_var.get().strip()
        if not raw_value:
            messagebox.showerror("输入错误", "请选择文档文件夹或一个/多个 Word/PDF 文件。")
            return None
        targets = [Path(item.strip().strip('"').strip("'")) for item in raw_value.split(";") if item.strip()]
        if not targets:
            messagebox.showerror("输入错误", "请选择文档文件夹或一个/多个 Word/PDF 文件。")
            return None
        self.document_targets = targets
        return targets

    @staticmethod
    def _parse_sheet_value(raw_value: str) -> str | int:
        value = raw_value.strip()
        if not value:
            return 0
        if value.isdigit():
            return max(int(value) - 1, 0)
        return value

    def _run_task(self, status: str, task: Callable[[], str], output_box: tk.Text) -> None:
        self._set_status(status)
        self._append_output(output_box, status)

        def worker() -> None:
            try:
                result_text = task()
                self.message_queue.put(("success", result_text, output_box))
            except (OfficePilotError, FileNotFoundError, ValueError, OSError) as exc:
                self.logger.warning("GUI 操作未完成: %s", exc)
                self.message_queue.put(("error", str(exc), output_box))
            except Exception as exc:
                self.logger.exception("GUI 发生未预期错误")
                self.message_queue.put(("error", f"发生未预期错误：{exc}", output_box))

        threading.Thread(target=worker, daemon=True).start()

    def _process_queue(self) -> None:
        while not self.message_queue.empty():
            message_type, message, output_box = self.message_queue.get()
            if message_type == "success":
                self._append_output(output_box, message)
                self._set_status("完成")
                messagebox.showinfo("操作完成", "操作已完成，生成文件路径已显示在输出框中。")
            else:
                self._append_output(output_box, f"错误：{message}")
                self._set_status("操作失败")
                messagebox.showerror("操作失败", message)
        self.after(100, self._process_queue)

    def _append_output(self, output_box: tk.Text, message: str) -> None:
        output_box.configure(state=tk.NORMAL)
        output_box.insert(tk.END, f"{message}\n\n")
        output_box.see(tk.END)
        output_box.configure(state=tk.DISABLED)

    def _clear_output(self, output_box: tk.Text) -> None:
        output_box.configure(state=tk.NORMAL)
        output_box.delete("1.0", tk.END)
        output_box.configure(state=tk.DISABLED)
        self._set_status("输出已清空")
        messagebox.showinfo("清空完成", "输出内容已清空。")

    def _open_outputs_folder(self) -> None:
        output_dir = Path(self.config_data.get("project", {}).get("output_dir", "outputs")).resolve()
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            if sys.platform.startswith("win"):
                os.startfile(output_dir)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(output_dir)])
            else:
                subprocess.Popen(["xdg-open", str(output_dir)])
            self._set_status(f"已打开 outputs 文件夹：{output_dir}")
            messagebox.showinfo("打开完成", f"已打开 outputs 文件夹：{output_dir}")
        except Exception as exc:
            self.logger.warning("打开 outputs 文件夹失败: %s", exc)
            messagebox.showerror("打开失败", f"无法打开 outputs 文件夹：{exc}")

    def _set_status(self, message: str) -> None:
        self.status_var.set(message)

    def _center_window(self) -> None:
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = max((screen_width - width) // 2, 0)
        y = max((screen_height - height) // 2, 0)
        self.geometry(f"{width}x{height}+{x}+{y}")


def main() -> None:
    logging.captureWarnings(True)
    try:
        app = OfficePilotGUI()
    except Exception as exc:
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("OfficePilot 启动失败", str(exc))
            root.destroy()
        except Exception:
            print(f"OfficePilot GUI 启动失败：{exc}")
        return
    app.mainloop()


if __name__ == "__main__":
    main()
