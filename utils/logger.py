"""
logger.py — Centralised logging factory.

Every module in the application obtains its logger via::

    from utils.logger import AppLogger
    log = AppLogger.get_logger(__name__)

A single file handler (timestamped) and a console handler are attached to
the root logger on first use.  A Qt-signal-based handler can also be
attached so that log lines appear in the UI console panel in real time.
"""
from __future__ import annotations

import logging
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

from config import LOG_DIR

_LOG_FORMAT = "%(asctime)s  %(levelname)-8s  %(name)s — %(message)s"
_DATE_FMT   = "%Y-%m-%d %H:%M:%S"

_initialised = False


class _QtSignalHandler(logging.Handler):
    """Forwards log records to a PySide6 Signal(str)."""

    def __init__(self, signal) -> None:
        super().__init__()
        self._signal = signal

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._signal.emit(self.format(record))
        except Exception:
            self.handleError(record)


class AppLogger:
    """
    Factory for named loggers.  Call ``get_logger(name)`` in each module.
    The root logger is initialised exactly once (thread-safe via the GIL for
    the first call that happens before threads start).
    """

    _file_handler: Optional[logging.FileHandler] = None
    # Tracks the single active Qt-signal handler so it can be replaced
    # on subsequent processing runs (prevents duplicate log lines).
    _qt_handler: Optional[_QtSignalHandler] = None

    @classmethod
    def _ensure_init(cls) -> None:
        global _initialised
        if _initialised:
            return

        LOG_DIR.mkdir(parents=True, exist_ok=True)
        stamp    = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_file = LOG_DIR / f"run_{stamp}.log"

        fmt = logging.Formatter(_LOG_FORMAT, _DATE_FMT)

        cls._file_handler = logging.FileHandler(log_file, encoding="utf-8")
        cls._file_handler.setLevel(logging.DEBUG)
        cls._file_handler.setFormatter(fmt)

        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(fmt)

        root = logging.getLogger()
        root.setLevel(logging.DEBUG)
        root.addHandler(cls._file_handler)
        root.addHandler(console_handler)

        _initialised = True

    @classmethod
    def get_logger(cls, name: str) -> logging.Logger:
        """Return a named logger, initialising the root handlers if needed."""
        cls._ensure_init()
        return logging.getLogger(name)

    @classmethod
    def attach_qt_handler(cls, signal) -> _QtSignalHandler:
        """
        Attach a Qt-signal-based handler to the root logger so that log
        messages are forwarded to the UI console panel.

        Any previously attached Qt handler is removed first so that starting
        a new processing run does not cause duplicate log lines.

        Parameters
        ----------
        signal:
            A PySide6 ``Signal(str)`` instance.

        Returns
        -------
        _QtSignalHandler
            The newly attached handler.
        """
        cls._ensure_init()
        # Remove the previous Qt handler (if any) to prevent log duplication
        # when the user starts more than one processing run per session.
        if cls._qt_handler is not None:
            logging.getLogger().removeHandler(cls._qt_handler)
            cls._qt_handler = None

        fmt     = logging.Formatter(_LOG_FORMAT, _DATE_FMT)
        handler = _QtSignalHandler(signal)
        handler.setLevel(logging.INFO)
        handler.setFormatter(fmt)
        logging.getLogger().addHandler(handler)
        cls._qt_handler = handler
        return handler
