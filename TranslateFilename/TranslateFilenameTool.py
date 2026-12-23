"""Translate Filename — entry point (GUI and CLI)."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "Shared"))
from launching import utf8_output  # noqa: E402

if __name__ == "__main__":
    utf8_output()
    if len(sys.argv) > 1:
        from translate_logic import run_cli

        raise SystemExit(run_cli(sys.argv[1:]))
    from translate_gui import run_gui

    run_gui()
