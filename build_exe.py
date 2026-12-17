"""Build standalone ToolSlide.exe via PyInstaller (includes CPython 3.10.0 dis workaround)."""

from __future__ import annotations

import dis
import sys

import PyInstaller.__main__


def _patch_cpython_3100_dis_bug() -> None:
    """Fix bpo-45392 in CPython 3.10.0 where dis._unpack_opargs fails to reset extended_arg."""
    if sys.version_info[:3] != (3, 10, 0):
        return

    def _fixed_unpack_opargs(code):
        extended_arg = 0
        for i in range(0, len(code), 2):
            op = code[i]
            if op >= dis.HAVE_ARGUMENT:
                arg = code[i + 1] | extended_arg
                extended_arg = (arg << 8) if op == dis.EXTENDED_ARG else 0
            else:
                arg = None
                extended_arg = 0
            yield (i, op, arg)

    dis._unpack_opargs = _fixed_unpack_opargs


def main() -> None:
    _patch_cpython_3100_dis_bug()
    PyInstaller.__main__.run(
        [
            "--noconfirm",
            "--clean",
            "--onefile",
            "--windowed",
            "--name",
            "ToolSlide",
            "--icon",
            "assets/app_icon.ico",
            "--collect-all",
            "customtkinter",
            "--collect-data",
            "certifi",
            "--add-data",
            "app_config.json;.",
            "--add-data",
            "assets/app_icon.ico;assets",
            "--add-data",
            "assets/app_icon.png;assets",
            "main.py",
        ]
    )


if __name__ == "__main__":
    main()
