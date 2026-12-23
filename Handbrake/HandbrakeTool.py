"""
HandBrake Tool -- entry point (GUI and headless repeat).

Batch-encodes with the selected H.265 video encoder.
See handbrake_logic.py and handbrake_gui.py.
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "Shared"))
from launching import arguments, utf8_output  # noqa: E402

if __name__ == "__main__":
    utf8_output()
    args = arguments("Batch encode with HandBrake.").parse_args()
    if args.repeat:
        from handbrake_logic import run_repeat_last

        raise SystemExit(run_repeat_last(args.only_list, args.only_file))
    from handbrake_gui import run_gui

    run_gui(args.only_list, args.only_file)
