"""PySide6 front-end for the HandBrake tool."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from handbrake_logic import (
    CONFIG_DIR,
    VIDEO_ENCODERS,
    RANGE_UNIT_FRAMES,
    RANGE_UNIT_SECONDS,
    Settings,
    ValidationError,
    _delete_only_list_file,
    build_encode_options,
    build_initial_files_text,
    cancel_running_jobs,
    config_load_settings,
    config_save_settings,
    losslesscut_segments,
    parse_input_paths,
    parse_range_unit,
    run_encode,
)

from launching import remember

import uikit as ui
from uikit import icons

ACCENT = "#F59E42"


class HandBrakeWindow(ui.ToolWindow):
    def __init__(self, settings: Settings, files_text: str, only_list: Optional[str]):
        self.settings = settings
        self._only_list = only_list

        self.files = ui.PathList(
            empty_text="Drop videos or folders here\nFolders are scanned recursively",
            files_title="Select video files",
            noun="path",
        )
        self.files.set_text(files_text)
        files_card = ui.Card("Videos", "Select files and press the tool's button, drop them here, or add below.", icons.OPEN_FILE)
        files_card.add(self.files, 1)

        console = ui.ConsolePanel(placeholder="Pick a video encoder and files, then Encode. HandBrakeCLI progress streams here.")
        super().__init__(
            title="HandBrake Tool",
            tagline="Batch encode with H.265",
            glyph=icons.VIDEO,
            config_dir=CONFIG_DIR,
            inputs=files_card,
            console=console,
        )
        self.jobs = ui.JobHost(self, console)

        self.encode_btn = ui.button("Encode", "primary", icons.PLAY, "Encode every listed video (Ctrl+Enter).",
                                    self.encode, min_width=120)
        self.jobs.lock_while_running(self.encode_btn)
        self.header_actions.addWidget(self.encode_btn)

        self.add_page("encode", "Encode", icons.MOVIE, self._build_encode(), overline="Encoder & output",
                      on_run=self.encode)
        self.add_page("tuning", "Quality", icons.SPEED, self._build_tuning(), overline="Picture & rate",
                      on_run=self.encode)
        self.add_page("range", "Range", icons.CUT, self._build_range(), overline="Partial encode",
                      on_run=self.encode)
        self.files.changed.connect(self._files_changed)
        self._refresh_segments()

        note = ui.RailNote("Video encoders", "x265 uses the CPU. NVEnc requires a compatible NVIDIA GPU.")
        self.add_rail_note(note)
        self.on_close = self._shutdown
        self.on_receive = lambda m: self.files.set_paths(m["paths"]) if m["paths"] else None

    # ── pages ──────────────────────────────────────────────────────────────
    def _build_encode(self):
        s = self.settings
        current = VIDEO_ENCODERS.get(s.video_encoder, VIDEO_ENCODERS["x265"])
        self.encoder = ui.combo(VIDEO_ENCODERS.values(), current, "Choose the H.265 video encoder.")
        for index, encoder in enumerate(VIDEO_ENCODERS):
            self.encoder.setItemData(index, encoder)
        self.container = ui.Segmented(
            [("mp4", "MP4"), ("mkv", "MKV")],
            s.output_format if s.output_format in ("mp4", "mkv") else "mkv",
        )
        self.replace = ui.OptionRow(
            "Replace original",
            "After a successful encode the original goes to the Recycle Bin, but only when the new file "
            "is meaningfully smaller. Never when only a range is encoded.",
            s.replace_original,
        )
        self.keep_tracks = ui.OptionRow(
            "Keep all tracks & metadata",
            "Copies every audio track as-is, keeps every subtitle track, chapters, tags and HDR metadata. "
            "MP4 can't hold image subtitles (PGS/VobSub) or some audio codecs; use MKV to keep everything.",
            s.keep_all_tracks,
        )
        card = ui.Card("Video encoder", "Every file is encoded with the chosen video encoder.", icons.MOVIE)
        card.add(ui.field("Video encoder", self.encoder))
        card.add(ui.field("Container", self.container,
                          "Choose the output container."))
        card.add(self.keep_tracks)
        card.add(self.replace)
        return ui.page(card)

    def _build_tuning(self):
        s = self.settings
        self.max_side = ui.line_edit(s.max_side, "1920", "Longest side in pixels. Blank uses 1920.")
        self.quality = ui.line_edit(s.video_quality, "default", "Passed as -q. Lower is higher quality. Blank uses HandBrake's default.")
        self.framerate = ui.line_edit(s.video_framerate, "source", "Passed as -r. Blank preserves the source timing.")
        pic = ui.Card("Picture & quality", "Size, quality and frame rate for the selected encoder.", icons.SPEED)
        pic.add(ui.grid_fields(
            ui.field("Max picture side (px)", self.max_side),
            ui.field("Video quality (-q)", self.quality),
            ui.field("Frame rate (-r)", self.framerate),
            columns=3,
        ))
        self.small_cutoff = ui.line_edit(s.small_file_cutoff_mb, "MB", "Inputs smaller than this use the values on the right.")
        self.small_quality = ui.line_edit(s.small_file_quality, "-q", "Replaces Video quality for small inputs.")
        self.small_framerate = ui.line_edit(s.small_file_framerate, "-r", "Blank falls back to the normal frame rate.")
        small = ui.Card("Small files", "Different -q / -r for inputs below a size cutoff.", icons.FILTER)
        small.add(ui.grid_fields(
            ui.field("Smaller than (MB)", self.small_cutoff),
            ui.field("Quality (-q)", self.small_quality),
            ui.field("Frame rate (-r)", self.small_framerate),
            columns=3,
        ))
        return ui.page(pic, small)

    def _build_range(self):
        s = self.settings
        self.range_unit = ui.Segmented([(RANGE_UNIT_FRAMES, "Frames"), (RANGE_UNIT_SECONDS, "Seconds")],
                                       parse_range_unit(s.frame_range_unit))
        self.range_start = ui.line_edit(s.frame_range_start, "start",
                                        "Frames: first frame (zero-based). Seconds: 12.5 or 1:30. Blank = beginning.")
        self.range_end = ui.line_edit(s.frame_range_end, "end",
                                      "Frames: last frame (inclusive). Seconds: 42 or 0:01:05.5. Blank = to the end.")
        card = ui.Card("Encode part of each file", "Leave both blank to encode everything.", icons.CUT)
        card.add(ui.field("Unit", self.range_unit))
        card.add(ui.grid_fields(ui.field("Start", self.range_start), ui.field("End", self.range_end)))
        self.segment = ui.combo([], tip="Select a LosslessCut segment to fill the range in seconds.")
        self.segment.currentIndexChanged.connect(self._select_segment)
        cuts = ui.Card("LosslessCut segments", "Choose one segment for a single input video. "
                       "Projects are detected beside the video.", icons.CUT)
        cuts.add(ui.field("Segment", self.segment))
        cuts.add(ui.button("Refresh projects", "ghost", icons.FILTER, "Search again for project files.",
                           self._refresh_segments))
        return ui.page(card, cuts)

    def _files_changed(self) -> None:
        # Do not carry a selected project's range over to a different source.
        previous = self.segment.currentData()
        if (previous is not None and self.range_unit.value() == RANGE_UNIT_SECONDS
                and self.range_start.text() == str(previous.start)
                and self.range_end.text() == str(previous.end)):
            self.range_start.clear()
            self.range_end.clear()
        self.segment.blockSignals(True)
        self.segment.setCurrentIndex(0)
        self.segment.blockSignals(False)
        self._refresh_segments()

    def _refresh_segments(self) -> None:
        previous = self.segment.currentData()
        paths = self._file_paths()
        self.segment.blockSignals(True)
        self.segment.clear()
        if len(paths) != 1:
            self.segment.addItem("Add exactly one video to see its segments")
        else:
            segments = losslesscut_segments(paths[0])
            if not segments:
                self.segment.addItem("No matching project segments found")
            else:
                self.segment.addItem("Select a segment…")
                for segment in segments:
                    name = f" · {segment.name}" if segment.name else ""
                    self.segment.addItem(
                        f"{segment.project.name} · Segment {segment.index}{name} · "
                        f"{segment.start:.3f}–{segment.end:.3f} s", segment)
                    if segment == previous:
                        self.segment.setCurrentIndex(self.segment.count() - 1)
        self.segment.blockSignals(False)

    def _select_segment(self, _index: int) -> None:
        segment = self.segment.currentData()
        if segment is not None:
            self.range_unit.set_value(RANGE_UNIT_SECONDS)
            self.range_start.setText(str(segment.start))
            self.range_end.setText(str(segment.end))

    # ── running ────────────────────────────────────────────────────────────
    def _collect(self) -> Settings:
        return Settings(
            video_encoder=self.encoder.currentData(),
            max_side=self.max_side.text().strip() or "1920",
            video_quality=self.quality.text().strip(),
            video_framerate=self.framerate.text().strip(),
            small_file_cutoff_mb=self.small_cutoff.text().strip(),
            small_file_quality=self.small_quality.text().strip(),
            small_file_framerate=self.small_framerate.text().strip(),
            frame_range_start=self.range_start.text().strip(),
            frame_range_end=self.range_end.text().strip(),
            frame_range_unit=self.range_unit.value(),
            output_format=self.container.value(),
            replace_original=self.replace.isChecked(),
            keep_all_tracks=self.keep_tracks.isChecked(),
            files_text=self.files.text(),
        )

    def _file_paths(self) -> list[Path]:
        return parse_input_paths(self.files.text())

    def encode(self) -> None:
        if self.jobs.is_running():
            self.toast("A job is already running")
            return
        paths = self._file_paths()
        if not paths:
            self.toast("Add videos first")
            return
        settings = self._collect()
        try:
            options = build_encode_options(settings)
        except ValidationError as ex:
            ui.dialogs.error(self, "Check the settings", str(ex))
            return
        self.settings = settings
        config_save_settings(settings)
        remember(CONFIG_DIR, f"Encode with {VIDEO_ENCODERS[settings.video_encoder]} to {settings.output_format.upper()}")
        n = len(paths)
        self.jobs.start(
            f"Encode · {VIDEO_ENCODERS[settings.video_encoder]} · {n} file{'s' if n != 1 else ''}",
            lambda emit: run_encode(paths, options, on_output=emit),
            cancel=cancel_running_jobs,
            inputs=paths,
        )

    def _shutdown(self) -> None:
        if self.jobs.is_running():
            cancel_running_jobs()
            self.jobs.runner.wait(3.0)
        try:
            config_save_settings(self._collect())
        except OSError:
            pass
        _delete_only_list_file(self._only_list)


def run_gui(
    initial_only_list: Optional[str] = None,
    initial_only_files: Optional[list[str]] = None,
) -> None:
    ui.create_app("HandBrakeTool", ACCENT)
    settings = config_load_settings()
    files_text = build_initial_files_text(settings.files_text, initial_only_list, initial_only_files)
    win = HandBrakeWindow(settings, files_text, initial_only_list)
    win.restore_ui()
    win.run_app()
