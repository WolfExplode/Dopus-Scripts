"""How the file manager and these tools talk to each other. The same for every tool.

Starting:  <Tool>.py [--gui | --repeat] [--only-list FILE] [--only-file PATH]... [tool options]
           --repeat runs the last job without a window. It never falls back to an older file list.
Handing over: an open window that isn't busy listens on the named pipe DopusScripts.<ToolId> for
           {"paths": [...], "folder": "...", "page": "..."} and shows that selection.
           While a job runs nobody listens, so the next click opens a second window.
Results:   when Tandem started the tool, every finished job leaves a small JSON file in results_dir():
           {"tool", "title", "ok", "summary", "inputs", "files", "made", "renames"}
           files    what came out, to select
           made     the new files among them that can be thrown away without losing anything
           renames  [[from, to], ...] of files that were renamed or moved
Last job:  repeat.txt in the tool's settings folder says in words what --repeat would do.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
import time
import uuid
from pathlib import Path
from typing import Any, Iterable, Optional

_connected = bool(os.environ.get("TANDEM_CONSOLE"))


def utf8_output() -> None:
    for stream in (sys.stdin, sys.stdout, sys.stderr):
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except (OSError, ValueError):
                pass


def arguments(description: str) -> argparse.ArgumentParser:
    """A parser with the options every tool understands."""
    parser = argparse.ArgumentParser(description=description)
    parser.add_argument("--gui", action="store_true", help="Open the window (the default).")
    parser.add_argument("--repeat", action="store_true", help="Run the last job again, without a window.")
    parser.add_argument("--only-list", metavar="FILE", help="UTF-8 file with one path per line.")
    parser.add_argument("--only-file", action="append", default=[], metavar="PATH", help="One path. Can be repeated.")
    return parser


def free_path(path: Path, taken: Iterable[Path] = ()) -> Path:
    """path, or path with _1, _2 ... before the extension if something has that name already."""
    used = {os.path.normcase(os.fspath(p)) for p in taken}
    out, n = path, 0
    while out.exists() or os.path.normcase(os.fspath(out)) in used:
        n += 1
        out = path.with_name(f"{path.stem}_{n}{path.suffix}")
    return out


def pipe_name(tool: str) -> str:
    return os.environ.get("DOPUS_SCRIPTS_PIPE_PREFIX", "") + "DopusScripts." + tool  # the prefix keeps tests apart


def results_dir() -> Path:
    return Path(tempfile.gettempdir()) / "dopus-scripts-results"


def connect() -> None:
    """Tandem has sent this window something, so it wants to hear the results."""
    global _connected
    _connected = True


def remember(config_dir: Path, title: str) -> None:
    try:
        config_dir.mkdir(parents=True, exist_ok=True)
        (config_dir / "repeat.txt").write_text(title, encoding="utf-8")
    except OSError:
        pass


def report(tool: str, title: str, result: Any, inputs: Iterable[Any] = ()) -> None:
    """Tell Tandem how a job went. Does nothing when something else started the tool."""
    if not _connected:
        return

    def existing(name: str) -> list[str]:
        return [os.fspath(p) for p in getattr(result, name, None) or [] if Path(p).exists()]

    data = {
        "tool": tool,
        "title": title,
        "ok": bool(getattr(result, "ok", False)),
        "summary": str(getattr(result, "summary", "") or getattr(result, "message", "")),
        "inputs": [os.fspath(p) for p in inputs],
        "files": existing("files"),
        "made": existing("made"),
        "renames": [[os.fspath(a), os.fspath(b)] for a, b in getattr(result, "renames", None) or []],
    }
    try:
        folder = results_dir()
        folder.mkdir(parents=True, exist_ok=True)
        name = f"{time.time_ns()}-{uuid.uuid4().hex[:6]}"
        part = folder / (name + ".part")
        part.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        part.replace(folder / (name + ".json"))  # so that it is never read half-written
    except OSError:
        pass


def read_message(raw: bytes) -> Optional[dict]:
    try:
        data = json.loads(raw.decode("utf-8"))
    except ValueError:
        return None
    if not isinstance(data, dict):
        return None
    paths = data.get("paths")
    return {
        "paths": [p for p in paths if isinstance(p, str)] if isinstance(paths, list) else [],
        "folder": str(data.get("folder") or ""),
        "page": str(data.get("page") or ""),
    }
