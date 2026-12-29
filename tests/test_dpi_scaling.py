"""Real-process tests verifying System DPI Aware configuration on ToolSlideApp."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent


def _run_system_dpi_probe() -> dict:
    """Launch a fresh Python subprocess to verify Win32 System DPI awareness."""
    code = (
        "import json\n"
        "from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker\n"
        "from ui.dpi_scaling import get_process_dpi_awareness, get_system_dpi\n"
        "from tests.conftest import make_test_app\n"
        "app = make_test_app()\n"
        "try:\n"
        "    app.update_idletasks()\n"
        "    out = {\n"
        "        'awareness': get_process_dpi_awareness(),\n"
        "        'system_dpi': get_system_dpi(),\n"
        "        'widget_scaling': ScalingTracker.get_widget_scaling(app),\n"
        "        'window_scaling': ScalingTracker.get_window_scaling(app),\n"
        "        'deactivated': ScalingTracker.deactivate_automatic_dpi_awareness,\n"
        "    }\n"
        "    print('PROBE_JSON:' + json.dumps(out))\n"
        "finally:\n"
        "    app.destroy()\n"
    )
    proc = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        timeout=30,
        check=True,
    )
    for line in reversed(proc.stdout.splitlines()):
        if line.startswith("PROBE_JSON:"):
            return json.loads(line[len("PROBE_JSON:") :])
    raise AssertionError(f"Probe output missing JSON. stdout={proc.stdout!r}, stderr={proc.stderr!r}")


def test_app_uses_system_dpi_awareness_and_matches_system_scale():
    if sys.platform != "win32":
        pytest.skip("Win32 System DPI awareness test only runs on Windows")
    data = _run_system_dpi_probe()
    expected_scale = data["system_dpi"] / 96.0
    assert data["awareness"] == 1
    assert data["deactivated"] is True
    assert data["widget_scaling"] == pytest.approx(expected_scale, abs=1e-3)
    assert data["window_scaling"] == pytest.approx(expected_scale, abs=1e-3)
