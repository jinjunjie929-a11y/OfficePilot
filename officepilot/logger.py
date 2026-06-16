from __future__ import annotations

import logging
from pathlib import Path


def setup_logger(config: dict) -> logging.Logger:
    """Configure a console and file logger for the project."""
    logger = logging.getLogger("officepilot")
    logger.handlers.clear()

    log_config = config.get("logging", {})
    project_config = config.get("project", {})
    level_name = str(log_config.get("level", "INFO")).upper()
    level = getattr(logging, level_name, logging.INFO)

    log_dir = Path(project_config.get("log_dir", "outputs/logs"))
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / log_config.get("file_name", "officepilot.log")

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(formatter)
    file_handler.setLevel(level)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    console_handler.setLevel(level)

    logger.setLevel(level)
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    logger.propagate = False

    return logger
