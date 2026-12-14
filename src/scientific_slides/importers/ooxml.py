"""Read Office Open XML packages: parts, relationships, and DrawingML colors.

The package is an untrusted ZIP archive. Parts are read by name and never
extracted, every part is size-limited before it is decompressed, and
relationship targets are resolved inside the package; external targets are
reported to the caller, never fetched.
"""

from __future__ import annotations

import colorsys
import posixpath
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.etree.ElementTree import Element

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
A14 = "{http://schemas.microsoft.com/office/drawing/2010/main}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
ASVG = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}"
DSP = "{http://schemas.microsoft.com/office/drawing/2008/diagram}"
DC = "{http://purl.org/dc/elements/1.1/}"

EMU_PER_PIXEL = 9525  # 914400 EMU per inch at 96 CSS pixels per inch.
EMU_PER_POINT = 12700

MAX_XML_BYTES = 64 * 1024 * 1024
MAX_MEDIA_BYTES = 2 * 1024 * 1024 * 1024

# Markup-compatibility branches written for these extensions are understood:
# a14 carries native equations and p14 media, the rest only annotations.
SUPPORTED_EXTENSIONS = frozenset(("a14", "p14", "p15", "a16", "asvg", "p159", "a15", "wp14"))


class PackageError(ValueError):
    """The file is not a PowerPoint package this importer can read."""


@dataclass(frozen=True)
class Relationship:
    id: str
    type: str
    target: str
    external: bool

    @property
    def kind(self) -> str:
        return self.type.rsplit("/", 1)[-1]


def _resolve_alternates(element: Element) -> None:
    """Replace each mc:AlternateContent with the branch this reader understands."""
    index = 0
    while index < len(element):
        child = element[index]
        if child.tag == MC + "AlternateContent":
            chosen = None
            for branch in child:
                if branch.tag == MC + "Choice":
                    required = set((branch.get("Requires") or "").split())
                    if required and required <= SUPPORTED_EXTENSIONS:
                        chosen = branch
                        break
                elif branch.tag == MC + "Fallback":
                    chosen = branch
                    break
            replacement = list(chosen) if chosen is not None else []
            element[index:index + 1] = replacement
            continue  # Inspect the substituted elements at the same index.
        _resolve_alternates(child)
        index += 1


class Package:
    def __init__(self, path: Path):
        try:
            self.archive = zipfile.ZipFile(path)
        except (zipfile.BadZipFile, OSError) as error:
            raise PackageError(f"Not a PowerPoint .pptx file: {path} ({error})") from error
        self.names = {info.filename: info for info in self.archive.infolist()}
        if "ppt/presentation.xml" not in self.names:
            raise PackageError(f"Not a PowerPoint presentation (no ppt/presentation.xml): {path}")
        self._xml: dict[str, Element] = {}
        self._rels: dict[str, dict[str, Relationship]] = {}

    def close(self) -> None:
        self.archive.close()

    def __enter__(self) -> "Package":
        return self

    def __exit__(self, *_: object) -> None:
        self.close()

    def has(self, name: str) -> bool:
        return name in self.names

    def size(self, name: str) -> int:
        return self.names[name].file_size

    def read(self, name: str, limit: int = MAX_MEDIA_BYTES) -> bytes:
        info = self.names.get(name)
        if info is None:
            raise PackageError(f"Missing package part: {name}")
        if info.file_size > limit:
            raise PackageError(f"Package part is too large ({info.file_size} bytes): {name}")
        with self.archive.open(info) as stream:
            data = stream.read(limit + 1)
        if len(data) > limit:
            raise PackageError(f"Package part is too large: {name}")
        return data

    def xml(self, name: str) -> Element:
        cached = self._xml.get(name)
        if cached is None:
            try:
                cached = ET.fromstring(self.read(name, MAX_XML_BYTES))
            except ET.ParseError as error:
                raise PackageError(f"Malformed XML in {name}: {error}") from error
            _resolve_alternates(cached)
            self._xml[name] = cached
        return cached

    def relationships(self, part: str) -> dict[str, Relationship]:
        cached = self._rels.get(part)
        if cached is not None:
            return cached
        folder, name = posixpath.split(part)
        rels_name = posixpath.join(folder, "_rels", name + ".rels")
        result: dict[str, Relationship] = {}
        if self.has(rels_name):
            for element in self.xml(rels_name).iter(REL + "Relationship"):
                target = element.get("Target", "")
                external = element.get("TargetMode") == "External"
                if not external:
                    target = posixpath.normpath(
                        target.lstrip("/") if target.startswith("/") else posixpath.join(folder, target)
                    )
                result[element.get("Id", "")] = Relationship(element.get("Id", ""), element.get("Type", ""), target, external)
        self._rels[part] = result
        return result

    def related(self, part: str, kind: str) -> list[Relationship]:
        return [rel for rel in self.relationships(part).values() if rel.kind == kind]

    def target(self, part: str, rid: str | None) -> Relationship | None:
        if not rid:
            return None
        return self.relationships(part).get(rid)


# ---------------------------------------------------------------- colors

PRESET_COLORS = {
    "black": "000000", "white": "ffffff", "red": "ff0000", "green": "008000", "blue": "0000ff",
    "yellow": "ffff00", "cyan": "00ffff", "magenta": "ff00ff", "gray": "808080", "grey": "808080",
    "darkGray": "a9a9a9", "lightGray": "d3d3d3", "orange": "ffa500", "purple": "800080",
    "navy": "000080", "darkBlue": "00008b", "darkRed": "8b0000", "darkGreen": "006400",
    "lime": "00ff00", "brown": "a52a2a", "pink": "ffc0cb", "silver": "c0c0c0", "gold": "ffd700",
    "teal": "008080", "maroon": "800000", "olive": "808000",
}
SYSTEM_COLORS = {"windowText": "000000", "window": "ffffff", "btnFace": "f0f0f0", "highlight": "0078d7"}
COLOR_TAGS = tuple(A + tag for tag in ("srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"))


@dataclass(frozen=True)
class Color:
    rgb: tuple[float, float, float]  # 0..1
    alpha: float = 1.0

    def hex(self, with_alpha: bool = True) -> str:
        value = "#" + "".join(f"{round(max(0.0, min(1.0, c)) * 255):02x}" for c in self.rgb)
        if with_alpha and self.alpha < 0.999:
            value += f"{round(max(0.0, min(1.0, self.alpha)) * 255):02x}"
        return value

    @property
    def luminance(self) -> float:
        def channel(c: float) -> float:
            return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
        r, g, b = (channel(c) for c in self.rgb)
        return 0.2126 * r + 0.7152 * g + 0.0722 * b

    def distance(self, other: "Color") -> float:
        return max(abs(a - b) for a, b in zip(self.rgb, other.rgb))


def _hex_rgb(value: str) -> tuple[float, float, float]:
    value = (value or "000000").strip().lstrip("#")
    if len(value) != 6:
        value = "000000"
    try:
        return tuple(int(value[i:i + 2], 16) / 255 for i in (0, 2, 4))  # type: ignore[return-value]
    except ValueError:
        return (0.0, 0.0, 0.0)


class Theme:
    def __init__(self, element: Element | None):
        self.colors: dict[str, str] = {}
        self.line_widths: list[int] = []
        self.major_font = self.minor_font = ""
        if element is None:
            return
        scheme = element.find(f"{A}themeElements/{A}clrScheme")
        if scheme is not None:
            for child in scheme:
                name = child.tag.split("}")[-1]
                for value in child:
                    if value.tag == A + "srgbClr":
                        self.colors[name] = value.get("val", "000000")
                    elif value.tag == A + "sysClr":
                        self.colors[name] = value.get("lastClr") or SYSTEM_COLORS.get(value.get("val", ""), "000000")
        for line in element.iterfind(f"{A}themeElements/{A}fmtScheme/{A}lnStyleLst/{A}ln"):
            self.line_widths.append(int(line.get("w", "9525") or 9525))
        major = element.find(f"{A}themeElements/{A}fontScheme/{A}majorFont/{A}latin")
        minor = element.find(f"{A}themeElements/{A}fontScheme/{A}minorFont/{A}latin")
        self.major_font = major.get("typeface", "") if major is not None else ""
        self.minor_font = minor.get("typeface", "") if minor is not None else ""


DEFAULT_COLOR_MAP = {
    "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2", "accent1": "accent1", "accent2": "accent2",
    "accent3": "accent3", "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
    "hlink": "hlink", "folHlink": "folHlink",
}


def color_map(element: Element | None, base: dict[str, str] | None = None) -> dict[str, str]:
    result = dict(base or DEFAULT_COLOR_MAP)
    if element is not None:
        for key in DEFAULT_COLOR_MAP:
            if element.get(key):
                result[key] = element.get(key, result[key])
    return result


def _apply(rgb: tuple[float, float, float], alpha: float, transforms: list[Element]) -> Color:
    hue, light, sat = colorsys.rgb_to_hls(*rgb)
    r, g, b = rgb
    for transform in transforms:
        name = transform.tag.split("}")[-1]
        try:
            value = int(transform.get("val", "0")) / 100000
        except ValueError:
            continue
        if name in ("lumMod", "lumOff"):
            hue, light, sat = colorsys.rgb_to_hls(r, g, b)
            light = light * value if name == "lumMod" else light + value
            r, g, b = colorsys.hls_to_rgb(hue, max(0.0, min(1.0, light)), sat)
        elif name in ("satMod", "satOff"):
            hue, light, sat = colorsys.rgb_to_hls(r, g, b)
            sat = sat * value if name == "satMod" else sat + value
            r, g, b = colorsys.hls_to_rgb(hue, light, max(0.0, min(1.0, sat)))
        elif name == "tint":
            r, g, b = (c + (1 - c) * (1 - value) for c in (r, g, b))
        elif name == "shade":
            r, g, b = (c * value for c in (r, g, b))
        elif name == "alpha":
            alpha = value
        elif name == "alphaMod":
            alpha *= value
        elif name == "alphaOff":
            alpha += value
        elif name == "inv":
            r, g, b = 1 - r, 1 - g, 1 - b
        elif name == "gray":
            r = g = b = 0.2126 * r + 0.7152 * g + 0.0722 * b
    return Color((r, g, b), max(0.0, min(1.0, alpha)))


def resolve_color(
    element: Element | None, theme: Theme, colors: dict[str, str], placeholder: Color | None = None
) -> Color | None:
    """Resolve a color element (or its container) to an RGB color."""
    if element is None:
        return None
    if element.tag not in COLOR_TAGS:
        element = next((child for child in element if child.tag in COLOR_TAGS), None)
        if element is None:
            return None
    tag = element.tag.split("}")[-1]
    if tag == "srgbClr":
        rgb = _hex_rgb(element.get("val", "000000"))
    elif tag == "schemeClr":
        name = element.get("val", "tx1")
        if name == "phClr":
            if placeholder is None:
                return None
            rgb, base_alpha = placeholder.rgb, placeholder.alpha
            return _apply(rgb, base_alpha, list(element))
        name = colors.get(name, name)
        rgb = _hex_rgb(theme.colors.get(name, "000000"))
    elif tag == "sysClr":
        rgb = _hex_rgb(element.get("lastClr") or SYSTEM_COLORS.get(element.get("val", ""), "000000"))
    elif tag == "prstClr":
        rgb = _hex_rgb(PRESET_COLORS.get(element.get("val", ""), "000000"))
    elif tag == "scrgbClr":
        rgb = tuple(int(element.get(key, "0")) / 100000 for key in ("r", "g", "b"))  # type: ignore[assignment]
    else:  # hslClr
        hue = int(element.get("hue", "0")) / 21600000
        sat = int(element.get("sat", "0")) / 100000
        light = int(element.get("lum", "0")) / 100000
        rgb = colorsys.hls_to_rgb(hue, light, sat)
    return _apply(rgb, 1.0, list(element))


def emu_to_px(value: float) -> float:
    return value / EMU_PER_PIXEL


def number(value: str | None, default: float = 0.0) -> float:
    try:
        return float(value) if value is not None else default
    except ValueError:
        return default
