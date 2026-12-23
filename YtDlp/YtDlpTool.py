"""
yt-dlp Downloader: entry point (GUI and headless repeat).

  YtDlpTool.py [--gui] [--dest DIR]   open the window; URL comes from the clipboard
  YtDlpTool.py --repeat --dest DIR    download the clipboard URL with saved settings

See ytdlp_logic.py and ytdlp_gui.py.
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "Shared"))
from launching import arguments, utf8_output  # noqa: E402

if __name__ == "__main__":
    utf8_output()
    parser = arguments("yt-dlp downloader. The URL comes from the clipboard.")
    parser.add_argument("--dest", default="", metavar="DIR", help="Folder to save into.")
    args = parser.parse_args()
    if args.repeat:
        from ytdlp_logic import run_repeat

        raise SystemExit(run_repeat(args.dest))
    from ytdlp_gui import run_gui

    run_gui(args.dest)
