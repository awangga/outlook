"""Centralized logging helpers for Outlook parser modules."""

from __future__ import annotations

import logging
from typing import Optional


def _configure_root_logger() -> logging.Logger:
    """Ensure the root logger for this package is configured only once."""
    logger = logging.getLogger("outlook_parser")
    if not logger.handlers:
        handler = logging.StreamHandler()
        formatter = logging.Formatter(
            fmt="%(asctime)s - %(levelname)s - %(name)s - %(message)s",
        )
        handler.setFormatter(formatter)
        logger.addHandler(handler)
        logger.setLevel(logging.INFO)
        logger.propagate = False
    return logger


def get_logger(name: Optional[str] = None) -> logging.Logger:
    """Return a logger scoped to this package (child loggers inherit config)."""
    root_logger = _configure_root_logger()
    if name and name != root_logger.name:
        return root_logger.getChild(name)
    return root_logger


def log_message(message: str, level: str = "info", logger_name: Optional[str] = None, *args, **kwargs) -> None:
    """A convenience wrapper around the package logger's log methods."""
    logger = get_logger(logger_name)
    method = getattr(logger, level.lower(), logger.info)
    method(message, *args, **kwargs)

