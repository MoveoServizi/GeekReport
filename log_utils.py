from __future__ import annotations

import logging

from config import ACTIVITY_LOG_FILE, LOGS_DIR

LOGS_DIR.mkdir(parents=True, exist_ok=True)
LOG_PATH = ACTIVITY_LOG_FILE

logger = logging.getLogger("medicair_activity")
logger.setLevel(logging.INFO)

if not logger.handlers:
    handler = logging.FileHandler(LOG_PATH, encoding="utf-8")
    formatter = logging.Formatter("%(asctime)s %(message)s", "%Y-%m-%d %H:%M:%S")
    handler.setFormatter(formatter)
    logger.addHandler(handler)


def log_activity(message: str) -> None:
    logger.info(message)
