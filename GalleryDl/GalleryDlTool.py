"""gallery-dl Pinterest scraper: entry point. See gallerydl_logic.py and gallerydl_gui.py."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "Shared"))
from launching import arguments, utf8_output  # noqa: E402

if __name__ == "__main__":
    utf8_output()
    args = arguments("Pinterest scraper. --repeat scrapes the board chosen last.").parse_args()
    if args.repeat:
        from gallerydl_logic import run_repeat

        raise SystemExit(run_repeat())
    from gallerydl_gui import run_gui

    run_gui()
