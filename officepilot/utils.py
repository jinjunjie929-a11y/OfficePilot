from __future__ import annotations

from datetime import datetime
from pathlib import Path


def timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def ensure_directory(path: str | Path) -> Path:
    directory = Path(path)
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def resolve_existing_path(raw_path: str, expected: str) -> Path:
    cleaned_path = raw_path.strip().strip('"').strip("'").strip("“”").strip("‘’")
    path = Path(cleaned_path).expanduser()
    if not path.exists():
        raise FileNotFoundError(f"路径不存在: {path}")
    if expected == "file" and not path.is_file():
        raise FileNotFoundError(f"不是有效文件: {path}")
    if expected == "directory" and not path.is_dir():
        raise FileNotFoundError(f"不是有效文件夹: {path}")
    return path
