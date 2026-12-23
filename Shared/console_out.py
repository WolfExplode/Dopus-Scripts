"""Print a job's output to the console, with progress lines rewriting themselves.

The windows use it to repeat their activity log to whoever started them (Tandem shows it in
its console, and says so by setting TANDEM_CONSOLE). The headless commands use it to print.
"""

from __future__ import annotations

import os
import shutil
import sys

_COLOURS = {"accent": "1;36", "error": "31", "warn": "33", "ok": "1;32", "muted": "90"}


class ConsoleOut:
    def __init__(self, enabled: bool = True):
        self.enabled = enabled and sys.stdout is not None
        self._open = False  # the last line has no line break yet
        self._length = 0  # of the last line

    @classmethod
    def for_window(cls) -> "ConsoleOut":
        return cls(bool(os.environ.get("TANDEM_CONSOLE")))

    def _write(self, text: str) -> None:
        if not self.enabled:
            return
        try:
            sys.stdout.write(text)
            sys.stdout.flush()
        except (OSError, ValueError):  # nobody is listening any more; the job goes on
            self.enabled = False

    def emit(self, text: str, replace_last: bool = False, tone: str = "") -> None:
        """Same shape as an OutputSink: replace_last marks a line that redraws the one before."""
        text = str(text)
        if replace_last:
            if sys.stdout is not None and self.enabled and sys.stdout.isatty():
                text = text[: max(20, shutil.get_terminal_size().columns - 1)]  # a wrapped line can't be redrawn
            self._write(("\r" if self._open else "") + text.ljust(self._length))
        else:
            colour = _COLOURS.get(tone)
            self._write(("\n" if self._open else "") + (f"\x1b[{colour}m{text}\x1b[0m" if colour else text))
        self._length = len(text)
        self._open = True

    def end(self) -> None:
        """Finish the last line, so that whatever prints next starts on its own."""
        if self._open:
            self._write("\n")
        self._open = False
        self._length = 0
