from __future__ import annotations

from pathlib import Path
from typing import Any

import yaml

from officepilot.exceptions import ConfigError


DEFAULT_CONFIG_PATH = Path("config.yaml")


def load_config(config_path: str | Path = DEFAULT_CONFIG_PATH) -> dict[str, Any]:
    """Load YAML configuration and ensure required runtime directories exist."""
    path = Path(config_path)
    if not path.exists():
        raise ConfigError(f"配置文件不存在: {path.resolve()}")

    try:
        with path.open("r", encoding="utf-8") as file:
            config = yaml.safe_load(file) or {}
    except yaml.YAMLError as exc:
        raise ConfigError(f"配置文件格式错误: {exc}") from exc

    project = config.setdefault("project", {})
    output_dir = Path(project.get("output_dir", "outputs"))
    log_dir = Path(project.get("log_dir", output_dir / "logs"))
    output_dir.mkdir(parents=True, exist_ok=True)
    log_dir.mkdir(parents=True, exist_ok=True)
    project["output_dir"] = str(output_dir)
    project["log_dir"] = str(log_dir)

    return config
