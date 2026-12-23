"""Lossless split and assembly of JPEG Motion Photos."""
from __future__ import annotations

import base64
import hashlib
import json
import re
import struct
from dataclasses import dataclass
from pathlib import Path

JPEG_EXTENSIONS = {".jpg", ".jpeg"}
COMPONENT_SUFFIXES = (".still.jpg", ".motion.mp4", ".motion.json")
XMP_HEADER = b"http://ns.adobe.com/xap/1.0/\x00"
MOTION_NAME = b"MotionPhoto_Data"
JPEG_MARKER = re.compile(rb"\xff+([^\x00\xff])")
XML_TAG = re.compile(rb"<[\w.:-]+(?:\s[^<>]*?)?/?>")
XML_ATTRIBUTE = re.compile(rb"""([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")
XMP_NAMESPACES = {
    b"http://ns.google.com/photos/1.0/camera/": b"camera:",
    b"http://ns.google.com/photos/1.0/container/item/": b"item:",
}
NUMBER = struct.Struct("<I")
SEF_ENTRY = struct.Struct("<III")


@dataclass
class MotionXmp:
    packet: slice
    fields: dict[bytes, re.Match[bytes]]
    length: re.Match[bytes] | None

    def number(self, key: bytes, default: int) -> int:
        match = self.fields.get(key)
        return int(attribute_value(match)) if match else default


def jpeg_layout(data: bytes) -> tuple[int, list[slice]]:
    """Find the real EOI and XMP segments, skipping JPEG segment payloads."""
    if not data.startswith(b"\xff\xd8"):
        raise ValueError("Expected a JPEG image.")
    position = 2
    in_scan = False
    packets = []
    while marker := JPEG_MARKER.search(data, position):
        if not in_scan and marker.start() != position:
            break
        code = marker[1][0]
        position = marker.end()
        if code == 0xD9:
            return position, packets
        if in_scan and 0xD0 <= code <= 0xD7:
            continue
        if position + 2 > len(data):
            break
        end = position + int.from_bytes(data[position:position + 2], "big")
        if not position + 2 <= end <= len(data):
            break
        if code == 0xE1 and data.startswith(XMP_HEADER, position + 2, end):
            packets.append(slice(position + 2 + len(XMP_HEADER), end))
        in_scan = code == 0xDA
        position = end
    raise ValueError("JPEG end-of-image marker could not be located.")


def attribute_value(match: re.Match[bytes]) -> bytes:
    return match[2] if match[2] is not None else match[3]


def motion_xmp(data: bytes, packet: slice) -> MotionXmp:
    matches = list(XML_ATTRIBUTE.finditer(data, packet.start, packet.stop))
    prefixes = {
        match[1][6:] + b":": XMP_NAMESPACES[attribute_value(match)]
        for match in matches
        if match[1].startswith(b"xmlns:") and attribute_value(match) in XMP_NAMESPACES
    }

    def attributes(matches):
        for match in matches:
            prefix, sep, name = match[1].partition(b":")
            if sep and prefix + sep in prefixes:
                yield prefixes[prefix + sep] + name, match

    fields = dict(attributes(matches))
    items = []
    for tag in XML_TAG.finditer(data, packet.start, packet.stop):
        if b"Semantic" not in tag[0]:
            continue
        attrs = dict(attributes(XML_ATTRIBUTE.finditer(data, tag.start(), tag.end())))
        if semantic := attrs.get(b"item:Semantic"):
            items.append((attribute_value(semantic), attrs))
    video_items = [attrs for semantic, attrs in items if semantic == b"MotionPhoto"]
    if video_items:
        if len(video_items) != 1 or items[-1][0] != b"MotionPhoto":
            raise ValueError("Unsupported XMP directory. The MP4 must be the final item.")
        length = video_items[0].get(b"item:Length")
        if length is None:
            raise ValueError("The XMP Motion Photo item has no length.")
    else:
        length = None
    return MotionXmp(packet, fields, length)


def samsung_index(data: bytes, jpeg_end: int, origin: int = 0) -> tuple[int, list[tuple[int, int, int]]]:
    """Return the SEF header offset and (directory entry, record start, size)."""
    if not data.endswith(b"SEFT") or len(data) < 20:
        raise ValueError("Invalid Samsung SEF trailer.")
    header = len(data) - 8 - NUMBER.unpack_from(data, len(data) - 8)[0]
    if not 0 <= header <= len(data) - 20 or data[header:header + 4] != b"SEFH":
        raise ValueError("Invalid Samsung SEF header.")
    count = NUMBER.unpack_from(data, header + 8)[0]
    if header + 12 + count * SEF_ENTRY.size != len(data) - 8:
        raise ValueError("Invalid Samsung SEF directory size.")
    entries = []
    for entry in range(header + 12, len(data) - 8, SEF_ENTRY.size):
        _, offset, size = SEF_ENTRY.unpack_from(data, entry)
        start = origin + header - offset
        if not jpeg_end <= start <= start + size <= origin + header:
            raise ValueError("Invalid Samsung SEF record bounds.")
        entries.append((entry, start, size))
    return header, entries


def mp4_boxes(data: bytes, start: int, end: int):
    while start < end:
        if start + 8 > end:
            raise ValueError("Incomplete MP4 box header.")
        size, kind = struct.unpack_from(">I4s", data, start)
        header_size = 8
        if size == 1:
            if start + 16 > end:
                raise ValueError("Incomplete extended MP4 box header.")
            size = struct.unpack_from(">Q", data, start + 8)[0]
            header_size = 16
        elif size == 0:
            size = end - start
        if not header_size <= size <= end - start:
            raise ValueError("Invalid MP4 box size.")
        yield kind, start + header_size, start + size
        start += size


def mp4_duration_us(data: bytes, start: int, end: int) -> int:
    boxes = list(mp4_boxes(data, start, end))
    kinds = {kind for kind, _, _ in boxes}
    if not boxes or boxes[0][0] != b"ftyp" or not {b"moov", b"mdat"} <= kinds:
        raise ValueError("Expected a standalone MP4 with movie and media data.")
    _, movie, movie_end = next(box for box in boxes if box[0] == b"moov")
    children = list(mp4_boxes(data, movie, movie_end))
    has_video = False
    duration = 0
    for kind, body, limit in children:
        if kind == b"mvhd":
            if limit - body >= 20 and data[body] == 0:
                scale, ticks = struct.unpack_from(">II", data, body + 12)
            elif limit - body >= 32 and data[body] == 1:
                scale, ticks = struct.unpack_from(">IQ", data, body + 20)
            else:
                raise ValueError("Invalid MP4 movie header.")
            if scale:
                duration = ticks * 1_000_000 // scale
        if kind == b"trak":
            for child, media, media_end in mp4_boxes(data, body, limit):
                if child == b"mdia":
                    has_video |= any(
                        tag == b"hdlr" and data[pos + 8:min(pos + 12, stop)] == b"vide"
                        for tag, pos, stop in mp4_boxes(data, media, media_end)
                    )
    if not has_video:
        raise ValueError("The MP4 contains no video track.")
    return duration


@dataclass
class MotionPhoto:
    jpeg_end: int
    video_start: int
    video_end: int


def inspect_motion_photo(data: bytes) -> MotionPhoto:
    jpeg_end, packets = jpeg_layout(data)
    xmp = [motion_xmp(data, packet) for packet in packets]
    sef_header, entries = None, []
    candidates = []
    if data.endswith(b"SEFT"):
        sef_header, entries = samsung_index(data, jpeg_end)
        for _, start, size in entries:
            if size < 8:
                continue
            tag, name_length = struct.unpack_from("<II", data, start)
            payload = start + 8 + name_length
            if tag == 0x0A300000 and data[start + 8:payload] == MOTION_NAME:
                candidates.append((payload, start + size))
    if not candidates:
        for info in xmp:
            if info.length and info.number(b"camera:MotionPhoto", 0) == 1:
                size = int(attribute_value(info.length))
            elif info.number(b"camera:MicroVideo", 0) == 1:
                size = info.number(b"camera:MicroVideoOffset", 0)
            else:
                continue
            if size > 0:
                candidates.append((len(data) - size, len(data)))
    if not candidates or len(set(candidates)) != 1:
        raise ValueError("No unambiguous JPEG Motion Photo video found.")
    start, end = candidates[0]
    if not jpeg_end <= start < end <= (sef_header if sef_header is not None else len(data)):
        raise ValueError("Motion Photo video offset is outside the payload.")
    mp4_duration_us(data, start, end)
    return MotionPhoto(jpeg_end, start, end)


def adjust_xmp(data: bytearray, info: MotionXmp, delta: int, duration: int) -> None:
    replacements = []
    if delta:
        for match in (info.length, info.fields.get(b"camera:MicroVideoOffset")):
            if match is None:
                continue
            old = attribute_value(match)
            size = int(old) + delta
            if size <= 0:
                raise ValueError("Invalid XMP video length after replacement.")
            replacements.append((match, str(size).encode("ascii").rjust(len(old), b"0")))

    # The Motion Photo spec uses -1 when the still has no associated video frame.
    if duration > 0:
        for key in (b"camera:MotionPhotoPresentationTimestampUs", b"camera:MicroVideoPresentationTimestampUs"):
            match = info.fields.get(key)
            if match is not None and int(attribute_value(match)) >= duration:
                replacements.append((match, b"-1"))

    if not replacements:
        return
    edits = []
    for match, value in replacements:
        group = 2 if match[2] is not None else 3
        start, end = match.span(group)
        edits.append((start - info.packet.start, end - info.packet.start, value))
    packet = bytes(data[info.packet])
    for start, end, value in sorted(edits, reverse=True):
        packet = packet[:start] + value + packet[end:]

    # Keep the APP1 size and downstream JPEG offsets fixed.
    growth = len(packet) - (info.packet.stop - info.packet.start)
    if growth:
        closing = packet.rfind(b"<?xpacket end")
        if closing < 0:
            closing = len(packet)
        before = packet[:closing]
        if growth > 0:
            if len(before) - len(before.rstrip(b" \t\r\n")) < growth:
                raise ValueError("The XMP packet has insufficient padding for the new video length.")
            before = before[:-growth]
        else:
            before += b" " * -growth
        packet = before + packet[closing:]
    data[info.packet] = packet


def adjust_samsung_trailer(
    after: bytearray, jpeg_end: int, start: int, end: int, delta: int
) -> None:
    header, entries = samsung_index(after, jpeg_end, origin=end)
    for entry, record, size in entries:
        if record < end and record + size > start:
            if record >= start or record + size != end:
                raise ValueError("Unsupported overlapping Samsung SEF records.")
            size += delta
        new_record = record if record < start else record + delta
        offset = end + header + delta - new_record
        if not 0 <= offset <= 0xFFFFFFFF or not 0 <= size <= 0xFFFFFFFF:
            raise ValueError("Replacement MP4 exceeds Samsung SEF bounds.")
        struct.pack_into("<II", after, entry + 4, offset, size)


def component_root(path: Path) -> Path | None:
    for suffix in COMPONENT_SUFFIXES:
        if len(path.name) > len(suffix) and path.name.lower().endswith(suffix):
            return path.with_name(path.name[:-len(suffix)])
    return None


def component_paths(root: Path) -> tuple[Path, Path, Path]:
    still, clip, sidecar = (root.with_name(root.name + suffix) for suffix in COMPONENT_SUFFIXES)
    return still, clip, sidecar


def write_components(outputs: dict[Path, bytes]) -> None:
    """Never replace existing files. Roll back files created by a failed split."""
    written = []
    try:
        for path, data in outputs.items():
            try:
                file = path.open("xb")
            except FileExistsError:
                if path.read_bytes() != data:
                    raise FileExistsError(f"Output already exists with different content: {path}") from None
            else:
                written.append(path)
                with file:
                    file.write(data)
    except OSError:
        for path in written:
            path.unlink(missing_ok=True)
        raise


def split_motion_photo(source: Path) -> tuple[Path, Path, Path]:
    data = source.read_bytes()
    photo = inspect_motion_photo(data)
    jpeg = data[:photo.jpeg_end]
    video = data[photo.video_start:photo.video_end]
    metadata = {
        "version": 1,
        "jpeg_sha256": hashlib.sha256(jpeg).hexdigest(),
        "video_size": len(video),
        "video_sha256": hashlib.sha256(video).hexdigest(),
        "before_video": base64.b64encode(data[photo.jpeg_end:photo.video_start]).decode("ascii"),
        "after_video": base64.b64encode(data[photo.video_end:]).decode("ascii"),
    }
    outputs = component_paths(source.with_suffix(""))
    sidecar = (json.dumps(metadata, indent=2) + "\n").encode("ascii")
    write_components(dict(zip(outputs, (jpeg, video, sidecar))))
    return outputs


def recombine_motion_photo(root: Path) -> Path:
    still, clip, sidecar = component_paths(root)
    jpeg = still.read_bytes()
    video = clip.read_bytes()
    metadata = json.loads(sidecar.read_text(encoding="utf-8"))
    try:
        if metadata["version"] != 1:
            raise ValueError("Unsupported Motion Photo sidecar version.")
        if metadata["jpeg_sha256"] != hashlib.sha256(jpeg).hexdigest():
            raise ValueError("The still JPEG differs from the original split. Use the matching still.")
        before = base64.b64decode(metadata["before_video"], validate=True)
        after = base64.b64decode(metadata["after_video"], validate=True)
        size = metadata["video_size"]
        if type(size) is not int or size <= 0:
            raise ValueError("Invalid original video size in the sidecar.")
    except (KeyError, TypeError) as exc:
        raise ValueError("Invalid Motion Photo sidecar.") from exc

    start = len(jpeg) + len(before)
    delta = len(video) - size
    if metadata.get("video_sha256") != hashlib.sha256(video).hexdigest():
        duration = mp4_duration_us(video, 0, len(video))
        jpeg_end, packets = jpeg_layout(jpeg)
        jpeg_bytes = bytearray(jpeg)
        after_bytes = bytearray(after)
        for packet in packets:
            adjust_xmp(jpeg_bytes, motion_xmp(jpeg, packet), delta, duration)
        if delta and after.endswith(b"SEFT"):
            adjust_samsung_trailer(after_bytes, jpeg_end, start, start + size, delta)
        jpeg, after = bytes(jpeg_bytes), bytes(after_bytes)

    rebuilt = jpeg + before + video + after
    photo = inspect_motion_photo(rebuilt)
    if (photo.video_start, photo.video_end) != (start, start + len(video)):
        raise ValueError("The sidecar does not match the Motion Photo layout.")
    output = root.with_name(root.name + ".recombined_MP.jpg")
    write_components({output: rebuilt})
    return output
