"""后台读取线程：把耗时的读取放到子线程，避免卡住界面。"""

from __future__ import annotations

import logging
import threading
from typing import Callable

from PySide6.QtCore import QThread, Signal

from app.services.excel_reader import ExcelReadError, LoadCancelled

log = logging.getLogger(__name__)


class LoadWorker(QThread):
    """在子线程中执行 func(*args, cancel=回调)，通过信号把结果交回主线程。"""

    succeeded = Signal(int, object)
    failed = Signal(int, str)

    def __init__(self, request_id: int, func: Callable, *args, parent=None):
        super().__init__(parent)
        self._request_id = request_id
        self._func = func
        self._args = args
        self._cancelled = threading.Event()

    def run(self) -> None:
        try:
            result = self._func(*self._args, cancel=self._cancelled.is_set)
        except LoadCancelled:
            return
        except ExcelReadError as exc:
            self.failed.emit(self._request_id, str(exc))
            return
        except Exception:
            log.exception("后台读取时出现未预期的错误")
            self.failed.emit(self._request_id, "发生未预期的错误，详细信息已写入日志文件。")
            return
        self.succeeded.emit(self._request_id, result)

    def cancel(self) -> None:
        self._cancelled.set()
