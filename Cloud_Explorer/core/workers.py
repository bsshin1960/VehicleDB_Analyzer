"""백그라운드 작업 실행을 위한 QThread 워커 모듈 (취소 및 진행률 지원)."""
from __future__ import annotations

import threading
import traceback
from typing import Any, Callable

from PySide6.QtCore import QThread, Signal


class TaskCancelledError(Exception):
    """사용자가 전송 작업을 취소했을 때 발생하는 예외."""


class TaskWorker(QThread):
    """GUI 프리징 없이 Google Drive API 작업을 백그라운드에서 실행하는 워커."""

    progress = Signal(int, str)
    finished_ok = Signal(object)
    cancelled = Signal(str)
    failed = Signal(str)

    def __init__(
        self,
        fn: Callable[..., Any],
        *args: Any,
        pass_progress: bool = False,
        pass_cancel: bool = False,
        **kwargs: Any,
    ):
        super().__init__()
        self._fn = fn
        self._args = args
        self._kwargs = kwargs
        self._pass_progress = pass_progress
        self._pass_cancel = pass_cancel
        self.cancel_event = threading.Event()

    def request_cancel(self) -> None:
        self.cancel_event.set()

    def run(self) -> None:
        try:
            if self._pass_progress:
                self._kwargs["progress_cb"] = self._emit_progress
            if self._pass_cancel:
                self._kwargs["cancel_event"] = self.cancel_event
            result = self._fn(*self._args, **self._kwargs)
            if self.cancel_event.is_set():
                self.cancelled.emit("사용자에 의해 작업이 취소되었습니다.")
            else:
                self.finished_ok.emit(result)
        except TaskCancelledError as exc:
            self.cancelled.emit(str(exc) or "사용자에 의해 작업이 취소되었습니다.")
        except Exception as exc:
            detail = str(exc) or traceback.format_exc()
            self.failed.emit(detail)

    def _emit_progress(self, pct: int, msg: str) -> None:
        self.progress.emit(max(0, min(100, int(pct))), str(msg))
