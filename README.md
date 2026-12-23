# Dopus-Scripts

Small Python desktop tools, started from Tandem or from Directory Opus buttons. Every tool is its own
window built on one shared PySide6 UI kit, so they all look and behave the same:
a rail of pages on the left, the page's options in the middle, and an activity
log on the right that streams the underlying program's output.

## Tools

| Folder | Window | What it does | Opus button |
|---|---|---|---|
| `FFmpeg/` | FFmpeg Tool | Convert, cut, rotate/flip, cover art, audio streams, merge with chapters, timelapse frame sampling | `DOpus_ffmpeg.js`, `Rarely used scripts/DOpus_FrameExtractor.js` (opens the Timelapse page) |
| `Handbrake/` | HandBrake Tool | Batch encode with H.265 (NVEnc or x265), with quality/size/range controls | `DOpus_handbrake.js` |
| `ImageConverter/` | Image Converter | Convert (ImageMagick, cjxl, texconv for Skyrim DDS) and resize images | `DOpus_image_converter.js` |
| `Organize Files/` | Organize Files | Match marks, title cleanup, filename tags, JPG transfer, copy from list, text compare | `DOpus_OrganizeFiles.js` |
| `TranslateFilename/` | Translate Filename | Translate file names to English (DeepSeek or Kimi), review, rename, revert | `DOpus_translate_filename.js` |
| `YtDlp/` | yt-dlp | Download the clipboard URL (or a pasted `yt-dlp …` command) into the current folder | `UserCommands/DOpus_yt-dlp.js` |
| `GalleryDl/` | Pinterest | Scrape a Pinterest profile or board with gallery-dl | `UserCommands/DOpus_gallery-dl_pinterest.js` |

The other `UserCommands/*.js` buttons launch external programs and have no UI of their own.

Common behaviour:

- **Click** opens the window with the selection loaded. **Ctrl+click** repeats the
  last action headlessly (FFmpeg, HandBrake, Image Converter, Organize, and Pinterest from
  Tandem), renames straight away (Translate) or downloads the clipboard URL (yt-dlp).
  A repeat never falls back to an older file list.
- Existing files are never overwritten: a new file gets `_1`, `_2` … if its name is taken.
- Drop files or folders from Explorer onto any file list; Ctrl+V pastes paths; Delete removes
  the selected rows; double-click shows a file in Explorer.
- **Ctrl+Enter** runs the open page's main action; **Ctrl+1…9** switches pages.
- **Stop** in the activity panel cancels a running job; FFmpeg, HandBrake and the Image
  Converter also remove the half-written output.
- Settings live in `%APPDATA%\<ToolName>\settings.json`; window size, splitters and the
  last page are kept in `ui.json` next to it.

## Working with Tandem

All tools share `Shared/launching.py`, which describes the details:

- **Same options:** `--gui`, `--repeat`, `--only-list FILE` and `--only-file PATH`.
- **Handing over:** clicking the button again gives the new selection to the open window.
  A window that is running a job is left alone, and a second one opens.
- **Results:** when a job ends, Tandem hears what was made or renamed, so it can select the
  new files and undo them. Tools started from Opus skip this.

To add a tool, use `launching.arguments()` in its start-up script, set `on_receive` on its
window, and give its job results `files`, `made` or `renames`.

## Setup

Python 3.10+ on Windows. Install each tool's requirements, for example:

```powershell
pip install -r FFmpeg\requirements.txt
```

All tools need `PySide6-Essentials`. External programs: FFmpeg/ffprobe on `PATH`,
HandBrakeCLI under Program Files\HandBrake, portable ImageMagick 7 (folder set on the
Image Converter's Encoders page), yt-dlp, gallery-dl.

The Opus scripts find each tool next to themselves (`..\<Tool>\<Tool>.py`) and fall
back to `C:\Users\WXP\Documents\GitHub\Dopus-Scripts\…`; each script has a variable at
the top to point it elsewhere.

## Video thumbnails from LosslessCut

1. In LosslessCut, move the playhead to the desired frame and click **Mark thumbnail** beside **Capture frame**.
2. Select the MP4 or M4V in Directory Opus, open the FFmpeg Tool, and choose **Cover art → Apply thumbnail from LosslessCut**.

The tool looks for `video-proj.llc` next to `video.mp4`. If the project is elsewhere, add the `.llc` file to the same selection as the video. The action replaces any embedded cover in place and copies the existing video and audio streams. Display depends on the Windows thumbnail provider (for example, Icaros with embedded covers enabled).

## Layout

```
Shared/
  uikit/              PySide6 UI kit used by every window
    theme.py          palette + stylesheet (BetterGhub-style dark theme, one accent per tool)
    shell.py          ToolWindow: rail, header, pages, inputs/activity splitters, toasts
    widgets.py        Card, field/row helpers, Segmented, OptionRow, ActionRow, Pill, buttons
    paths.py          PathList (drag-and-drop file list), PathField, file pickers
    console.py        ConsolePanel: streaming log with status pill, progress and Stop
    jobs.py           JobRunner / JobHost: run work on a thread, stream output, report results
  launching.py        options, handing over a selection, and results: the same for every tool
  console_out.py      print job output; repeats a window's activity log to Tandem's console
  process_runner.py   run a console program with live output and cancel (downloaders)
  recycle_delete.py   send files to the Recycle Bin
<Tool>/
  <Tool>Tool.py       entry point: CLI flags, else the GUI
  *_logic.py          the work (no UI imports)
  *_gui.py            the window, built from uikit
```

For a design review, set `UIKIT_SNAPSHOT` to a folder and launch a tool: it renders every
page to `<folder>\<page>.png` and exits without touching saved settings.

```powershell
$env:UIKIT_SNAPSHOT = "$env:TEMP\snaps"; python FFmpeg\FFmpegTool.py
```
