"""Convert media that browsers cannot show, with tools found on PATH.

Quarkfoil itself decodes no video or vector metafile. Video goes through
FFmpeg (as for the editor's AVI and MKV import), raster formats such as TIFF
through FFmpeg too, and Windows metafiles (EMF, WMF) through Inkscape. A
missing tool is reported by name so that the user can install it.
"""

from __future__ import annotations

import json
import math
import re
import shutil
import subprocess
from pathlib import Path

# What a file is, from its first bytes. Extensions in PowerPoint packages are
# unreliable: pictures arrive as .bin or .jfif, and media names can carry URLs.
_SIGNATURES = (
    (b"\x89PNG\r\n\x1a\n", "png"),
    (b"\xff\xd8\xff", "jpg"),
    (b"GIF87a", "gif"),
    (b"GIF89a", "gif"),
    (b"BM", "bmp"),
    (b"II*\x00", "tiff"),
    (b"MM\x00*", "tiff"),
    (b"\xd7\xcd\xc6\x9a", "wmf"),
    (b"\x01\x00\x09\x00", "wmf"),
    (b"\x1a\x45\xdf\xa3", "webm"),
    (b"\x30\x26\xb2\x75\x8e\x66\xcf\x11", "wmv"),
    (b"II\xbc", "jxr"),
    (b"ID3", "mp3"),
)


def sniff(data: bytes) -> str | None:
    """The real format of a media file, as a lowercase extension."""
    head = data[:64]
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "webp"
    if head[:4] == b"RIFF" and head[8:12] == b"AVI ":
        return "avi"
    if head[:4] == b"RIFF" and head[8:12] == b"WAVE":
        return "wav"
    if len(head) >= 44 and head[40:44] == b" EMF":
        return "emf"
    if head[4:8] == b"ftyp":
        brand = head[8:12]
        if brand.startswith(b"qt"):
            return "mov"
        if brand.startswith((b"M4A", b"M4B")):
            return "m4a"
        return "mp4"
    for signature, kind in _SIGNATURES:
        if head.startswith(signature):
            return kind
    text = data[:2048].lstrip().lower()
    if text.startswith(b"<svg") or (text.startswith(b"<?xml") and b"<svg" in text):
        return "svg"
    return None


BROWSER_IMAGES = frozenset(("png", "jpg", "gif", "svg", "webp", "avif", "bmp"))
BROWSER_VIDEOS = frozenset(("mp4", "webm"))
IMAGES_FOR_FFMPEG = frozenset(("tiff",))
IMAGES_FOR_INKSCAPE = frozenset(("emf", "wmf"))
VIDEOS_FOR_FFMPEG = frozenset(("avi", "wmv", "mov", "mkv", "mpg", "mpeg", "m4v", "flv", "3gp", "ogv"))

INSTALL_HINTS = {
    "ffmpeg": "FFmpeg (https://ffmpeg.org; for example `sudo apt install ffmpeg`, `brew install ffmpeg`, "
              "or `winget install ffmpeg`)",
    "inkscape": "Inkscape (https://inkscape.org; for example `sudo apt install inkscape`, "
                "`brew install --cask inkscape`, or `winget install Inkscape.Inkscape`)",
}


class MissingTool(RuntimeError):
    def __init__(self, tool: str):
        super().__init__(f"{tool} is not installed")
        self.tool = tool


class ConversionFailed(RuntimeError):
    pass


def tool_for(kind: str) -> str | None:
    if kind in VIDEOS_FOR_FFMPEG or kind in IMAGES_FOR_FFMPEG:
        return "ffmpeg"
    if kind in IMAGES_FOR_INKSCAPE:
        return "inkscape"
    return None


def _require(tool: str) -> None:
    if shutil.which(tool) is None:
        raise MissingTool(tool)


def video_duration(source: Path) -> float | None:
    result = subprocess.run(
        ["ffprobe", "-v", "error", "-show_entries", "format=duration:stream=duration", "-of", "json", str(source)],
        capture_output=True,
        check=True,
        text=True,
        timeout=30,
    )
    metadata = json.loads(result.stdout)
    values = [metadata.get("format", {}).get("duration")]
    values.extend(stream.get("duration") for stream in metadata.get("streams", []))
    for value in values:
        try:
            duration = float(value)
        except (TypeError, ValueError):
            continue
        if math.isfinite(duration) and duration > 0:
            return duration
    return None


def video_codecs(source: Path) -> tuple[str | None, str | None]:
    result = subprocess.run(
        ["ffprobe", "-v", "error", "-show_entries", "stream=codec_type,codec_name", "-of", "json", str(source)],
        capture_output=True,
        check=True,
        text=True,
        timeout=30,
    )
    streams = json.loads(result.stdout).get("streams", [])
    video = next((item.get("codec_name") for item in streams if item.get("codec_type") == "video"), None)
    audio = next((item.get("codec_name") for item in streams if item.get("codec_type") == "audio"), None)
    return video, audio


def ffmpeg_encoders() -> set[str]:
    result = subprocess.run(
        ["ffmpeg", "-v", "error", "-encoders"], capture_output=True, check=True, text=True, timeout=30,
    )
    return {match.group(1) for line in result.stdout.splitlines() if (match := re.match(r"^\s*[VAS.].....\s+(\S+)", line))}


# Browsers decode H.264 only as 8-bit 4:2:0 with even dimensions; an
# uncompressed or 4:4:4 source would otherwise produce a file that will not play.
_BROWSER_PICTURE = ["-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2", "-pix_fmt", "yuv420p"]


def encoding_plan(encoders: set[str], audio: str | None = "unknown") -> tuple[str, list[str]]:
    """Encoder arguments that make a browser-playable file, H.264 MP4 if possible."""
    h264_encoder = next((name for name in ("libx264", "libopenh264") if name in encoders), None)
    if h264_encoder:
        video_args = ["-c:v", h264_encoder, *_BROWSER_PICTURE]
        if h264_encoder == "libx264":
            video_args += ["-crf", "23", "-preset", "veryfast"]
        audio_args = ["-c:a", "copy"] if audio in {None, "aac", "mp3"} else ["-c:a", "aac", "-b:a", "128k"]
        return ".mp4", [*video_args, *audio_args, "-movflags", "+faststart"]
    return ".webm", [
        "-c:v", "libvpx-vp9", "-pix_fmt", "yuv420p", "-crf", "32", "-b:v", "0", "-deadline", "good",
        "-cpu-used", "6", "-row-mt", "1", "-c:a", "libopus", "-b:a", "128k",
    ]


def video_conversion_plan(source: Path) -> tuple[str, list[str]]:
    video, audio = video_codecs(source)
    encoders = ffmpeg_encoders()
    if video == "h264":
        audio_args = ["-c:a", "copy"] if audio in {None, "aac", "mp3"} else ["-c:a", "aac", "-b:a", "128k"]
        return ".mp4", ["-c:v", "copy", *audio_args, "-movflags", "+faststart"]
    return encoding_plan(encoders, audio)


def _run(command: list[str], timeout: float) -> None:
    try:
        result = subprocess.run(command, capture_output=True, check=False, text=True, timeout=timeout)
    except subprocess.TimeoutExpired as error:
        raise ConversionFailed(f"{command[0]} took longer than {timeout:.0f} s") from error
    except OSError as error:
        raise ConversionFailed(f"{command[0]} could not run: {error}") from error
    if result.returncode:
        detail = (result.stderr or result.stdout).strip().splitlines()
        raise ConversionFailed(f"{command[0]} failed: {detail[-1] if detail else f'exit status {result.returncode}'}")


def convert_video(source: Path, directory: Path, stem: str) -> tuple[Path, Path]:
    """Convert a video for browsers; return the new file and a poster frame."""
    _require("ffmpeg")
    try:
        suffix, arguments = encoding_plan(ffmpeg_encoders())
    except (subprocess.SubprocessError, OSError) as error:
        raise ConversionFailed(f"ffmpeg could not list its encoders: {error}") from error
    target = directory / f"{stem}{suffix}"
    poster = directory / f"{stem}-poster.jpg"
    _run(["ffmpeg", "-v", "error", "-i", str(source), "-map", "0:v:0", "-map", "0:a?", *arguments, "-y", str(target)], 1800)
    _run(["ffmpeg", "-v", "error", "-i", str(source), "-map", "0:v:0", "-an", "-frames:v", "1", "-q:v", "2",
          "-y", str(poster)], 120)
    return target, poster


def convert_image(source: Path, kind: str, directory: Path, stem: str) -> Path:
    """Convert a raster image to PNG with FFmpeg, or a metafile to SVG with Inkscape."""
    tool = tool_for(kind)
    if tool == "ffmpeg":
        _require("ffmpeg")
        target = directory / f"{stem}.png"
        _run(["ffmpeg", "-v", "error", "-i", str(source), "-frames:v", "1", "-y", str(target)], 300)
        return target
    if tool == "inkscape":
        _require("inkscape")
        target = directory / f"{stem}.svg"
        _run(["inkscape", str(source), "--export-type=svg", f"--export-filename={target}"], 300)
        if not target.is_file() or target.stat().st_size == 0:
            raise ConversionFailed(f"Inkscape produced no SVG for {source.name}")
        target.write_bytes(scalable_svg(target.read_bytes()))
        return target
    raise ConversionFailed(f"No converter for .{kind} files")


_LENGTH = re.compile(rb'\b(width|height)="([0-9.]+)(mm|cm|in|pt|px)?"')
_PIXELS = {b"mm": 96 / 25.4, b"cm": 96 / 2.54, b"in": 96.0, b"pt": 96 / 72, b"px": 1.0, None: 1.0}


def scalable_svg(data: bytes) -> bytes:
    """Give an SVG without a view box one, so that it scales to the box it is shown in.

    Inkscape writes metafiles as SVG with a physical width and height but no
    view box; browsers then draw them at that size, unscaled and unclipped.
    """
    start = data.find(b"<svg")
    end = data.find(b">", start)
    if start < 0 or end < 0:
        return data
    tag = data[start:end]
    if b"viewBox" in tag:
        return data
    sizes = {match.group(1): float(match.group(2)) * _PIXELS[match.group(3)] for match in _LENGTH.finditer(tag)}
    if sizes.get(b"width", 0) <= 0 or sizes.get(b"height", 0) <= 0:
        return data
    box = f' viewBox="0 0 {sizes[b"width"]:.3f} {sizes[b"height"]:.3f}" preserveAspectRatio="none"'.encode()
    return data[:start + 4] + box + data[start + 4:]
