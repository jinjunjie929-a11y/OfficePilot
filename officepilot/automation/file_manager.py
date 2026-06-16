from __future__ import annotations

import csv
import hashlib
import logging
import shutil
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

from officepilot.exceptions import FileAutomationError
from officepilot.utils import ensure_directory, timestamp


@dataclass
class OperationResult:
    title: str
    rows: list[dict[str, str]]
    report_path: Path


class FileAutomation:
    def __init__(self, config: dict, logger: logging.Logger):
        self.config = config
        self.logger = logger
        self.output_dir = ensure_directory(config.get("project", {}).get("output_dir", "outputs"))
        self.output_dir_resolved = self.output_dir.resolve()
        automation_config = config.get("file_automation", {})
        self.rename_digits = int(automation_config.get("rename_digits", 3))
        self.hash_algorithm = automation_config.get("duplicate_hash_algorithm", "sha256")
        self.large_file_warning_mb = int(automation_config.get("large_file_warning_mb", 100))
        self.categories = self._build_category_lookup(automation_config.get("categories", {}))

    def batch_rename(self, folder: str | Path, prefix: str = "file", dry_run: bool = False) -> OperationResult:
        source_dir = Path(folder)
        self._validate_directory(source_dir)
        files = sorted(path for path in source_dir.iterdir() if path.is_file())
        if not files:
            raise FileAutomationError(f"文件夹中没有可重命名的文件: {source_dir}")

        rows = self._build_rename_plan(files, source_dir, prefix, dry_run)

        for row in rows:
            if dry_run:
                continue
            if row["status"] in {"conflict", "unchanged"}:
                self.logger.warning("跳过重命名: %s (%s)", row["original_path"], row["message"])
                continue
            original = Path(row["original_path"])
            target = Path(row["new_path"])
            try:
                original.rename(target)
                row["status"] = "renamed"
                self.logger.info("重命名: %s -> %s", original, target)
            except OSError as exc:
                row["status"] = "failed"
                row["message"] = str(exc)
                self.logger.exception("重命名失败: %s", original)

        report_name = "batch_rename_dry_run" if dry_run else "batch_rename"
        report_path = self._write_csv_report(report_name, rows)
        return OperationResult("批量重命名", rows, report_path)

    def classify_by_type(self, folder: str | Path, mode: str = "copy") -> OperationResult:
        source_dir = Path(folder)
        self._validate_directory(source_dir)
        if self._is_output_path(source_dir):
            raise FileAutomationError(f"不能把输出目录作为分类输入目录: {source_dir}")
        if mode not in {"copy", "move"}:
            raise FileAutomationError("分类模式只能是 copy 或 move")

        files = sorted(
            path for path in source_dir.iterdir() if path.is_file() and not self._is_output_path(path)
        )
        if not files:
            raise FileAutomationError(f"文件夹中没有可分类的文件: {source_dir}")

        target_root = ensure_directory(self.output_dir / f"classified_{timestamp()}")
        rows: list[dict[str, str]] = []

        for path in files:
            category = self.categories.get(path.suffix.lower(), "others")
            target_dir = ensure_directory(target_root / category)
            target = self._avoid_name_collision(target_dir / path.name, set())
            row = {
                "status": "",
                "mode": mode,
                "category": category,
                "source_path": str(path),
                "target_path": str(target),
                "message": "",
            }
            try:
                if mode == "move":
                    shutil.move(str(path), str(target))
                else:
                    shutil.copy2(path, target)
                row["status"] = "success"
                self.logger.info("文件分类(%s): %s -> %s", mode, path, target)
            except OSError as exc:
                row["status"] = "failed"
                row["message"] = str(exc)
                self.logger.exception("文件分类失败: %s", path)
            rows.append(row)

        report_path = self._write_csv_report("classify_files", rows)
        return OperationResult("按类型分类文件", rows, report_path)

    def find_duplicates(self, folder: str | Path, skip_large_files: bool = False) -> OperationResult:
        source_dir = Path(folder)
        self._validate_directory(source_dir)

        hash_map: dict[str, list[Path]] = defaultdict(list)
        files = sorted(path for path in source_dir.rglob("*") if path.is_file())
        if not files:
            raise FileAutomationError(f"文件夹中没有可检查的文件: {source_dir}")

        skipped_large_files = 0
        for path in files:
            try:
                file_size = path.stat().st_size
                if file_size >= self.large_file_warning_mb * 1024 * 1024:
                    self.logger.warning(
                        "检测到大文件，扫描可能较慢: %s (%s MB)",
                        path,
                        round(file_size / 1024 / 1024, 2),
                    )
                    if skip_large_files:
                        skipped_large_files += 1
                        continue
                file_hash = self._hash_file(path)
                hash_map[file_hash].append(path)
            except OSError as exc:
                self.logger.warning("跳过无法读取的文件: %s (%s)", path, exc)

        rows: list[dict[str, str]] = []
        group_index = 1
        for file_hash, paths in hash_map.items():
            if len(paths) < 2:
                continue
            for path in paths:
                rows.append(
                    {
                        "duplicate_group": str(group_index),
                        "hash": file_hash,
                        "file_path": str(path),
                        "size_bytes": str(path.stat().st_size),
                    }
                )
            group_index += 1

        if not rows:
            rows.append(
                {
                    "duplicate_group": "",
                    "hash": "",
                    "file_path": "",
                    "size_bytes": "",
                    "message": f"未发现重复文件，已跳过 {skipped_large_files} 个大文件"
                    if skipped_large_files
                    else "未发现重复文件",
                }
            )
        self.logger.info("重复文件扫描完成: %s, 重复组数量: %s", source_dir, max(group_index - 1, 0))
        report_path = self._write_csv_report("duplicate_files", rows)
        return OperationResult("查找重复文件", rows, report_path)

    def find_large_files(self, folder: str | Path) -> list[Path]:
        source_dir = Path(folder)
        self._validate_directory(source_dir)
        threshold = self.large_file_warning_mb * 1024 * 1024
        large_files: list[Path] = []
        for path in sorted(item for item in source_dir.rglob("*") if item.is_file()):
            try:
                if path.stat().st_size >= threshold:
                    large_files.append(path)
            except OSError as exc:
                self.logger.warning("跳过无法读取大小的文件: %s (%s)", path, exc)
        return large_files

    def _hash_file(self, path: Path) -> str:
        hash_obj = hashlib.new(self.hash_algorithm)
        with path.open("rb") as file:
            for chunk in iter(lambda: file.read(1024 * 1024), b""):
                hash_obj.update(chunk)
        return hash_obj.hexdigest()

    def _write_csv_report(self, name: str, rows: list[dict[str, str]]) -> Path:
        report_path = self._unique_report_path(name)
        fieldnames = sorted({key for row in rows for key in row.keys()})
        with report_path.open("w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(file, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)
        self.logger.info("操作报告已保存: %s", report_path)
        return report_path

    def _unique_report_path(self, name: str) -> Path:
        report_path = self.output_dir / f"{name}_{timestamp()}.csv"
        if not report_path.exists():
            return report_path
        counter = 1
        while True:
            candidate = self.output_dir / f"{name}_{timestamp()}_{counter}.csv"
            if not candidate.exists():
                return candidate
            counter += 1

    def _build_rename_plan(
        self,
        files: list[Path],
        source_dir: Path,
        prefix: str,
        dry_run: bool,
    ) -> list[dict[str, str]]:
        rows: list[dict[str, str]] = []
        planned_targets: set[Path] = set()
        for index, path in enumerate(files, start=1):
            target = source_dir / f"{prefix}_{index:0{self.rename_digits}d}{path.suffix.lower()}"
            status = "dry_run" if dry_run else "planned"
            message = ""
            target_key = target.resolve()
            path_key = path.resolve()

            if target_key == path_key:
                status = "unchanged"
                message = "目标文件名与原文件名相同"
            elif target_key in planned_targets:
                status = "conflict"
                message = "目标文件名与本次重命名计划中的其他文件冲突"
            elif target.exists():
                status = "conflict"
                message = "目标文件已存在，为避免覆盖已跳过"

            if status != "conflict":
                planned_targets.add(target_key)
            rows.append(
                {
                    "status": status,
                    "original_path": str(path),
                    "new_path": str(target),
                    "message": message,
                }
            )
        return rows

    @staticmethod
    def _validate_directory(path: Path) -> None:
        if not path.exists() or not path.is_dir():
            raise FileAutomationError(f"文件夹不存在或不可用: {path}")

    def _is_output_path(self, path: Path) -> bool:
        resolved = path.resolve()
        return resolved == self.output_dir_resolved or resolved.is_relative_to(self.output_dir_resolved)

    @staticmethod
    def _avoid_name_collision(target: Path, reserved: set[Path]) -> Path:
        if target not in reserved and not target.exists():
            return target
        stem = target.stem
        suffix = target.suffix
        parent = target.parent
        counter = 1
        while True:
            candidate = parent / f"{stem}_{counter}{suffix}"
            if candidate not in reserved and not candidate.exists():
                return candidate
            counter += 1

    @staticmethod
    def _build_category_lookup(categories: dict[str, list[str]]) -> dict[str, str]:
        lookup: dict[str, str] = {}
        for category, extensions in categories.items():
            for extension in extensions:
                normalized = extension.lower()
                if not normalized.startswith("."):
                    normalized = f".{normalized}"
                lookup[normalized] = category
        return lookup
