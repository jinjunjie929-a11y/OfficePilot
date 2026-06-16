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
from officepilot.excel.analyzer import ExcelAnalyzer
from officepilot.exceptions import OfficePilotError
from officepilot.logger import setup_logger


class OfficePilotGUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("OfficePilot")
        self.geometry("920x640")
        self.minsize(820, 560)

        self.config_data = load_config()
        self.logger = setup_logger(self.config_data)
        self.file_tool = FileAutomation(self.config_data, self.logger)
        self.excel_tool = ExcelAnalyzer(self.config_data, self.logger)
        self.message_queue: queue.Queue[tuple[str, str, tk.Text]] = queue.Queue()

        self.folder_var = tk.StringVar()
        self.rename_prefix_var = tk.StringVar(value="file")
        self.classify_mode_var = tk.StringVar(value="copy")
        self.excel_file_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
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
        notebook.add(automation_tab, text="办公自动化")
        notebook.add(excel_tab, text="Excel 数据分析")

        self._build_automation_tab(automation_tab)
        self._build_excel_tab(excel_tab)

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
        ttk.Radiobutton(classify_frame, text="复制", variable=self.classify_mode_var, value="copy").pack(side=tk.LEFT, padx=8)
        ttk.Radiobutton(classify_frame, text="移动", variable=self.classify_mode_var, value="move").pack(side=tk.LEFT, padx=8)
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
        parent.rowconfigure(4, weight=1)

        ttk.Label(parent, text="Excel 文件").grid(row=0, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.excel_file_var).grid(row=0, column=1, sticky=tk.EW, padx=8, pady=4)
        ttk.Button(parent, text="选择文件", command=self._choose_excel_file).grid(row=0, column=2, pady=4)

        ttk.Label(parent, text="工作表名称或序号").grid(row=1, column=0, sticky=tk.W, pady=4)
        ttk.Entry(parent, textvariable=self.sheet_var, width=24).grid(row=1, column=1, sticky=tk.W, padx=8, pady=4)
        ttk.Button(parent, text="一键分析", command=self._analyze_excel).grid(row=2, column=0, sticky=tk.W, pady=8)

        output_tools = ttk.Frame(parent)
        output_tools.grid(row=3, column=0, columnspan=3, sticky=tk.W, pady=(8, 0))
        ttk.Button(output_tools, text="清空输出", command=lambda: self._clear_output(self.excel_output)).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(output_tools, text="打开 outputs 文件夹", command=self._open_outputs_folder).pack(side=tk.LEFT)

        self.excel_output = self._create_output_box(parent)
        self.excel_output.grid(row=4, column=0, columnspan=3, sticky=tk.NSEW, pady=(8, 0))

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
            title="选择 Excel 文件",
            filetypes=[
                ("Excel 文件", "*.xlsx *.xls *.xlsm"),
                ("所有文件", "*.*"),
            ],
        )
        if file_path:
            self.excel_file_var.set(file_path)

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
        excel_path = self._get_required_path(self.excel_file_var, "请选择需要分析的 Excel 文件。")
        if excel_path is None:
            return
        sheet = self._parse_sheet_value(self.sheet_var.get())

        def task() -> str:
            result = self.excel_tool.analyze(excel_path, sheet)
            chart_lines = "\n".join(f"- {path.resolve()}" for path in result.chart_paths)
            return (
                f"Excel 分析完成。\n"
                f"数据规模：{result.rows} 行 x {result.columns} 列\n"
                f"表头位置：第 {result.header_row} 行\n"
                f"生成文件：\n"
                f"- Markdown 报告：{result.report_path.resolve()}\n"
                f"图表数量：{len(result.chart_paths)}\n"
                f"图表文件：\n"
                f"{chart_lines}"
            )

        self._run_task("正在分析 Excel 文件...", task, self.excel_output)

    def _get_required_path(self, variable: tk.StringVar, error_message: str) -> Path | None:
        raw_path = variable.get().strip().strip('"').strip("'").strip("“”").strip("‘’")
        if not raw_path:
            messagebox.showerror("输入错误", error_message)
            return None
        return Path(raw_path)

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
