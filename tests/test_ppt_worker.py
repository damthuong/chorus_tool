"""Real PowerPoint COM worker tests for timeout recovery and RPC disconnect detection."""

from __future__ import annotations

import threading

import pytest
import pywintypes

from core.ppt_worker import PowerPointWorker, _is_rpc_disconnect


def test_is_rpc_disconnect_matches_only_true_com_disconnect_errors():
    # Genuine COM disconnect / RPC unavailable HRESULTs
    assert _is_rpc_disconnect(pywintypes.com_error(-2147417848, "The object invoked has disconnected", None, None))
    assert _is_rpc_disconnect(pywintypes.com_error(-2147023174, "The RPC server is unavailable", None, None))
    assert _is_rpc_disconnect(pywintypes.com_error(-2147023170, "The remote procedure call failed", None, None))
    assert _is_rpc_disconnect(RuntimeError("COM error 0x80010108"))
    assert _is_rpc_disconnect(RuntimeError("The RPC server is unavailable."))
    assert _is_rpc_disconnect(RuntimeError("Object invoked has disconnected from its clients"))

    # Ordinary errors containing generic 'rpc' or 'disconnected' must NOT trigger retry
    assert not _is_rpc_disconnect(ValueError("invalid rpc parameter"))
    assert not _is_rpc_disconnect(RuntimeError("network disconnected"))
    assert not _is_rpc_disconnect(PermissionError("file is locked"))


@pytest.mark.com
def test_ppt_worker_timeout_recovers_with_isolated_queue_on_real_com():
    worker = PowerPointWorker()
    release_hang = threading.Event()
    old_thread_id: list[int] = []
    new_thread_id: list[int] = []

    try:
        # Warm up real PowerPoint COM so startup time does not affect the timeout test
        warm_version = worker.run(lambda app: str(app.Version), timeout=90.0)
        assert warm_version

        def _hung_job(_app):
            old_thread_id.append(threading.get_ident())
            release_hang.wait(timeout=10.0)
            return "late-result"

        with pytest.raises(TimeoutError, match="PowerPoint không phản hồi"):
            worker.run(_hung_job, timeout=0.3)

        # Unblock old thread so it would compete for the queue if queue isolation were broken
        release_hang.set()

        def _next_job(app):
            new_thread_id.append(threading.get_ident())
            return str(app.Version)

        next_version = worker.run(_next_job, timeout=90.0)
        assert next_version == warm_version
        assert old_thread_id and new_thread_id
        assert new_thread_id[0] != old_thread_id[0]
    finally:
        release_hang.set()
        worker.shutdown(timeout=10.0)
