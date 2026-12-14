"""Draw Office ink (InkML) as SVG.

PowerPoint keeps pen and highlighter strokes as InkML parts and shows a
Windows metafile only to readers that do not understand them. The strokes
themselves are simple to draw, so the importer uses those instead.

Coordinates use InkML's compact trace encoding: points are separated by
commas, channel values by spaces or signs, and a value prefixed with ``'`` or
``"`` is a first or second difference; the prefix stays in force for that
channel until another one appears (``!`` returns to explicit values).
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from xml.etree.ElementTree import Element

INK = "{http://www.w3.org/2003/InkML}"
XML_ID = "{http://www.w3.org/XML/1998/namespace}id"

_VALUE = re.compile(r"([!'\"]?)\s*(-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)")
_COLOR = re.compile(r"#[0-9A-Fa-f]{6}")
_UNITS_PER_CM = {"cm": 1.0, "mm": 0.1, "in": 2.54, "pt": 2.54 / 72, "himetric": 0.001}


@dataclass
class Brush:
    color: str = "#000000"
    width_cm: float = 0.05
    opacity: float = 1.0
    highlighter: bool = False
    pressure: bool = True


@dataclass
class Stroke:
    points: list[tuple[float, float]]
    brush: Brush
    scale: float = 1.0  # width factor from the pen pressure

    @property
    def width_cm(self) -> float:
        return self.brush.width_cm * self.scale


@dataclass
class Ink:
    strokes: list[Stroke]
    units_per_cm: float  # trace coordinate units per centimetre

    def bounds(self) -> tuple[float, float, float, float]:
        xs = [x for stroke in self.strokes for x, _ in stroke.points]
        ys = [y for stroke in self.strokes for _, y in stroke.points]
        return min(xs), min(ys), max(xs), max(ys)


def decode_trace(text: str, channels: int) -> list[list[float]]:
    """Decode one ``<trace>`` into points with ``channels`` values each."""
    points: list[list[float]] = []
    modes = ["!"] * channels
    last = [0.0] * channels
    velocity = [0.0] * channels
    for chunk in text.split(","):
        values = [(match.group(1), float(match.group(2))) for match in _VALUE.finditer(chunk)]
        if not values:
            continue
        point = []
        for index, (prefix, value) in enumerate(values[:channels]):
            if prefix:
                modes[index] = prefix
            if modes[index] == "!":
                velocity[index] = value - last[index]
                last[index] = value
            elif modes[index] == "'":
                velocity[index] = value
                last[index] += value
            else:
                velocity[index] += value
                last[index] += velocity[index]
            point.append(last[index])
        if len(point) >= 2:
            points.append(point)
    return points


def _brush(element: Element) -> Brush:
    brush = Brush()
    for prop in element.iter(INK + "brushProperty"):
        name, value = prop.get("name", ""), prop.get("value", "")
        if name == "color" and _COLOR.fullmatch(value):
            brush.color = value.upper()
        elif name == "width":
            try:
                brush.width_cm = float(value) * _UNITS_PER_CM.get(prop.get("units", "cm"), 1.0)
            except ValueError:
                pass
        elif name == "transparency":
            try:
                brush.opacity = max(0.0, min(1.0, 1 - float(value) / 255))
            except ValueError:
                pass
        elif name == "rasterOp" and value == "maskPen":
            brush.highlighter = True
        elif name == "ignorePressure" and value.lower() in ("1", "true"):
            brush.pressure = False
    return brush


def read(root: Element) -> Ink:
    """Read the strokes of an InkML document; raise ValueError if there are none."""
    channels = 2
    resolution = 1000.0
    force: tuple[int, float] | None = None  # channel index and full-scale value
    for context in root.iter(INK + "traceFormat"):
        found = context.findall(INK + "channel")
        channels = max(2, len(found))
        for index, channel in enumerate(found):
            if channel.get("name") == "F":
                try:
                    force = (index, float(channel.get("max", "")))
                except ValueError:
                    force = None
        break
    for prop in root.iter(INK + "channelProperty"):
        if prop.get("channel") == "X" and prop.get("name") == "resolution":
            try:
                value = float(prop.get("value", "1000"))
                units = (prop.get("units") or "1/cm").removeprefix("1/")
                resolution = value / _UNITS_PER_CM.get(units, 1.0)
            except ValueError:
                pass
            break
    brushes = {brush.get(XML_ID, ""): _brush(brush) for brush in root.iter(INK + "brush")}
    strokes = []
    for trace in root.iter(INK + "trace"):
        brush = brushes.get((trace.get("brushRef") or "").lstrip("#"), Brush())
        decoded = decode_trace(trace.text or "", channels)
        points = [(point[0], point[1]) for point in decoded]
        if not points:
            continue
        scale = 1.0
        if force and brush.pressure and force[1] > 0:
            # Windows ink draws the nominal width at half pressure; use the
            # stroke's mean pressure rather than varying it along the stroke.
            values = [point[force[0]] for point in decoded if len(point) > force[0]]
            if values:
                scale = max(0.25, min(1.5, sum(values) / len(values) / (force[1] / 2)))
        strokes.append(Stroke(points, brush, scale))
    if not strokes:
        raise ValueError("ink without strokes")
    return Ink(strokes, resolution or 1000.0)


def svg(ink: Ink, flip_h: bool = False, flip_v: bool = False) -> tuple[str, float]:
    """An SVG of the strokes and the margin, in trace units, added around them.

    The view box is the strokes' bounding box grown by half the widest brush,
    which is how far the pen reaches past the points PowerPoint frames.
    """
    left, top, right, bottom = ink.bounds()
    margin = max(stroke.width_cm for stroke in ink.strokes) * ink.units_per_cm / 2
    x0, y0 = left - margin, top - margin
    width, height = right - left + 2 * margin, bottom - top + 2 * margin
    paths = []
    for stroke in ink.strokes:
        brush = stroke.brush
        points = stroke.points
        if len(points) == 1:
            points = points + [(points[0][0] + 0.01, points[0][1])]
        data = "M" + " L".join(f"{x - x0:.1f} {y - y0:.1f}" for x, y in points)
        opacity = brush.opacity * (0.5 if brush.highlighter else 1.0)
        extra = f' stroke-opacity="{opacity:.2f}"' if opacity < 0.999 else ""
        paths.append(
            f'<path d="{data}" fill="none" stroke="{brush.color}" '
            f'stroke-width="{stroke.width_cm * ink.units_per_cm:.1f}" stroke-linecap="round" '
            f'stroke-linejoin="round"{extra}/>'
        )
    transform = ""
    if flip_h or flip_v:
        transform = (f' transform="translate({width if flip_h else 0:.1f} {height if flip_v else 0:.1f}) '
                     f'scale({-1 if flip_h else 1} {-1 if flip_v else 1})"')
    document = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.1f} {height:.1f}" '
        f'preserveAspectRatio="none"><g{transform}>{"".join(paths)}</g></svg>\n'
    )
    return document, margin
