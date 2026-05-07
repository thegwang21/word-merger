from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path


def setup_run_logger(directory: Path) -> tuple[logging.Logger, Path]:
    directory.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = directory / f"merge_log_{stamp}.txt"
    logger = logging.getLogger(f"word_merger.run.{stamp}")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    handler = logging.FileHandler(log_path, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logger.addHandler(handler)
    logger.propagate = False
    return logger, log_path
