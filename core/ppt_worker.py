"""Persistent single-thread STA PowerPoint COM worker to avoid 35-45s startup/quit overhead."""

from __future__ import annotations

import atexit
import gc
import queue
import threading
from concurrent.futures import Future
from typing import Any, Callable, TypeVar

T = TypeVar("T")


class PowerPointWorker:
    """Keeps a single hidden PowerPoint.Application instance warm on a dedicated STA thread."""

    def __init__(self) -> None:
        self._queue: queue.Queue[tuple[Callable[[Any], Any], Future] | None] = queue.Queue()
        self._thread: threading.Thread | None = None
        self._lock = threading.Lock()
        self._stopping = False
        self._closed = False

    def _ensure_started_locked(self) -> None:
        if self._thread is not None and self._thread.is_alive():
            return
        self._thread = threading.Thread(target=self._run_loop, name="PowerPointCOMWorker", daemon=True)
        self._thread.start()

    def _run_loop(self) -> None:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        ppt_app: Any = None
        try:
            while True:
                item = self._queue.get()
                if item is None:
                    break
                fn, fut = item
                if fut.set_running_or_notify_cancel():
                    try:
                        if ppt_app is None:
                            ppt_app = _create_ppt_instance(win32com)
                        try:
                            res = fn(ppt_app)
                        except Exception as first_exc:
                            # If COM server died/disconnected (e.g. RPC_E_DISCONNECTED), recreate once
                            if _is_rpc_disconnect(first_exc):
                                _safe_quit(ppt_app)
                                ppt_app = _create_ppt_instance(win32com)
                                res = fn(ppt_app)
                            else:
                                raise
                        fut.set_result(res)
                    except Exception as exc:
                        fut.set_exception(exc)
        finally:
            _safe_quit(ppt_app)
            ppt_app = None
            gc.collect()
            pythoncom.CoUninitialize()

    def run(self, fn: Callable[[Any], T]) -> T:
        """Execute a callable receiving the warm PowerPoint.Application and return its result."""
        while True:
            with self._lock:
                if self._closed:
                    raise RuntimeError("PowerPoint worker đã đóng cùng ứng dụng.")
                if not self._stopping:
                    self._ensure_started_locked()
                    fut: Future[T] = Future()
                    self._queue.put((fn, fut))
                    break
                stopping_thread = self._thread
            # A new request arriving as shutdown begins waits for the existing
            # COM server to exit, then starts a fresh worker without racing the sentinel.
            if stopping_thread is not None:
                stopping_thread.join()
            with self._lock:
                if self._thread is stopping_thread and (stopping_thread is None or not stopping_thread.is_alive()):
                    self._thread = None
                    self._stopping = False
        return fut.result()

    def shutdown(self, timeout: float = 5.0) -> None:
        """Shut down the warm PowerPoint instance and worker thread cleanly."""
        with self._lock:
            self._closed = True
            thread = self._thread
            if thread is None or not thread.is_alive():
                self._thread = None
                self._stopping = False
                return
            if not self._stopping:
                self._stopping = True
                self._queue.put(None)
        thread.join(timeout=timeout)
        with self._lock:
            if not thread.is_alive() and self._thread is thread:
                self._thread = None
                self._stopping = False


def _create_ppt_instance(win32com_mod) -> Any:
    app = win32com_mod.client.DispatchEx("PowerPoint.Application")
    try:
        app.DisplayAlerts = 1  # ppAlertsNone
    except Exception:
        pass
    return app


def _is_rpc_disconnect(exc: Exception) -> bool:
    msg = str(exc).lower()
    return "rpc" in msg or "0x80010108" in msg or "0x800706ba" in msg or "disconnected" in msg


def _safe_quit(ppt_app: Any) -> None:
    if ppt_app is None:
        return
    try:
        gc.collect()
        ppt_app.Quit()
    except Exception:
        pass


_DEFAULT_WORKER = PowerPointWorker()
atexit.register(_DEFAULT_WORKER.shutdown)


def run_in_ppt_worker(fn: Callable[[Any], T]) -> T:
    """Run a COM function on the shared warm PowerPoint worker."""
    return _DEFAULT_WORKER.run(fn)


def shutdown_ppt_worker() -> None:
    """Cleanly close the shared PowerPoint worker (call on app exit)."""
    _DEFAULT_WORKER.shutdown()
