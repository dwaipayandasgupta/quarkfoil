"""Convert a PowerPoint .pptx presentation into an editable Quarkfoil project.

This is a deterministic first pass meant to be refined, by a person or an LLM
agent, with the ordinary ``quarkfoil deck`` workflow. It reconstructs what the
package states exactly (text, native equations, pictures, shapes, lines,
tables, speaker notes, sections, hidden slides, simple entrance animations)
and records in an import report every object it approximated or could not
represent, so refinement can start from a list instead of a visual audit.

The package is read with the standard library only. Nothing is fetched: an
externally linked picture or video is reported, not downloaded.
"""

from __future__ import annotations

import hashlib
import math
import posixpath
import re
import struct
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable
from xml.etree.ElementTree import Element

import yaml

from .. import media as conversion
from . import inkml, omml
from .ooxml import (
    A, A14, ASVG, DC, P, P14, R, Color, Package, PackageError, Theme, color_map,
    emu_to_px, number, resolve_color,
)

M = omml.M
SLIDE_WIDTH_PX = 1280
SLIDE_HEIGHT_PX = 720

# Effective sizes at the 1280x720 canvas (see `quarkfoil deck guide
# reproduction`): one em is 32 px in grid cells and equation overlays, and
# 0.68 x 32 px for overlay prose and shape labels. One point is 4/3 px.
CELL_POINTS_PER_EM = 24.0
EQUATION_POINTS_PER_EM = 24.0
PROSE_POINTS_PER_EM = 16.32
KATEX_SCALE = 1.21  # .katex { font-size: 1.21em } in the vendored stylesheet

BROWSER_IMAGES = frozenset(("png", "jpg", "jpeg", "gif", "svg", "webp", "avif", "bmp", "ico"))
BROWSER_VIDEOS = frozenset(("mp4", "webm", "m4v", "ogv"))
# Extensions that name the same format, so a sniffed type does not rename them.
SAME_FORMAT = {"jpg": {"jpg", "jpeg", "jpe"}, "tiff": {"tif", "tiff"}, "mp4": {"mp4", "m4v"}}
MEDIA_NAMES = {
    "emf": "Windows metafile (EMF)", "wmf": "Windows metafile (WMF)", "tif": "TIFF", "tiff": "TIFF",
    "wdp": "HD Photo (WDP)", "jxr": "JPEG XR", "avi": "AVI video", "wmv": "WMV video", "mov": "QuickTime video",
    "mkv": "Matroska video", "mpg": "MPEG-1 video", "mpeg": "MPEG video", "flv": "Flash video",
    "3gp": "3GP video", "ogv": "Ogg video",
}
# Packages whose commands KaTeX provides, so an IguanaTeX preamble using them is safe.
KATEX_PACKAGES = {
    "amsmath", "amssymb", "amsfonts", "amsthm", "mathtools", "braket", "bm", "xcolor", "color",
    "graphicx", "mathrsfs", "cancel", "inputenc", "fontenc", "lmodern", "geometry",
}

SHAPE_MAP = {
    "rect": "rectangle", "flowChartProcess": "rectangle", "roundRect": "rounded-rectangle",
    "flowChartAlternateProcess": "rounded-rectangle", "snipRoundRect": "rounded-rectangle",
    "round2SameRect": "rounded-rectangle", "round1Rect": "rounded-rectangle", "ellipse": "ellipse",
    "flowChartConnector": "circle", "diamond": "diamond", "flowChartDecision": "diamond",
    "triangle": "triangle", "flowChartExtract": "triangle", "hexagon": "hexagon", "plus": "cross",
    "mathPlus": "cross", "mathMultiply": "x", "star5": "star", "star4": "star", "star6": "star",
    "star7": "star", "star8": "star", "cloud": "cloud", "cloudCallout": "cloud",
    "wedgeRectCallout": "callout", "wedgeRoundRectCallout": "callout", "wedgeEllipseCallout": "callout",
    "leftBrace": "left-brace", "rightBrace": "right-brace", "arc": "arc",
}
APPROXIMATE_SHAPES = {
    "snipRoundRect", "round2SameRect", "round1Rect", "star4", "star6", "star7", "star8",
    "cloudCallout", "wedgeEllipseCallout", "flowChartExtract",
}
LINE_GEOMETRIES = frozenset(("line", "straightConnector1"))
BENT_CONNECTORS = frozenset(("bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5"))
CURVED_CONNECTORS = frozenset(("curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5"))
DASHES = {
    "solid": "solid", "dash": "dash", "lgDash": "dash", "sysDash": "dash", "dashDot": "dash-dot",
    "lgDashDot": "dash-dot", "lgDashDotDot": "dash-dot", "sysDashDot": "dash-dot",
    "sysDashDotDot": "dash-dot", "dot": "dotted", "sysDot": "dotted",
}
ALIGNMENTS = {"l": "left", "ctr": "center", "r": "right", "just": "left", "dist": "center", "thaiDist": "left"}
TITLE_TYPES = frozenset(("title", "ctrTitle"))
CHROME_TYPES = frozenset(("dt", "sldNum", "hdr"))


# ---------------------------------------------------------------- model


@dataclass
class Run:
    kind: str  # "text", "math", or "break"
    text: str = ""
    display: bool = False
    bold: bool = False
    italic: bool = False
    strike: bool = False
    baseline: float = 0.0
    size: float = 18.0
    color: Color | None = None
    link: str | None = None


@dataclass
class Paragraph:
    runs: list[Run]
    level: int = 0
    bullet: str | None = None  # "-" or "1."
    start: int = 1
    align: str = "left"

    @property
    def visible_runs(self) -> list[Run]:
        return [run for run in self.runs if run.kind == "math" or (run.kind == "text" and run.text.strip())]

    @property
    def empty(self) -> bool:
        return not self.visible_runs

    @property
    def display_math(self) -> bool:
        visible = self.visible_runs
        return len(visible) == 1 and visible[0].kind == "math" and visible[0].display


@dataclass
class TextBody:
    paragraphs: list[Paragraph]
    insets: tuple[float, float, float, float] = (91440, 45720, 91440, 45720)
    anchor: str = "t"
    wrap: bool = True
    vertical: str = "horz"
    autofit: bool = False  # PowerPoint resizes the box to its text.

    @property
    def empty(self) -> bool:
        return all(paragraph.empty for paragraph in self.paragraphs)

    @property
    def runs(self) -> list[Run]:
        return [run for paragraph in self.paragraphs for run in paragraph.visible_runs]

    @property
    def only_math(self) -> bool:
        visible = [p for p in self.paragraphs if not p.empty]
        return bool(visible) and all(
            all(run.kind == "math" for run in p.visible_runs) for p in visible
        )

    def plain(self) -> str:
        lines = []
        for paragraph in self.paragraphs:
            parts = []
            for run in paragraph.runs:
                if run.kind == "text":
                    parts.append(run.text)
                elif run.kind == "math":
                    parts.append(f"${run.text}$")
                else:
                    parts.append(" ")
            lines.append("".join(parts).strip())
        return " ".join(line for line in lines if line)


@dataclass
class Item:
    sid: str
    name: str
    kind: str  # text, picture, shape, line, table, video, graphic, custom
    x: float
    y: float
    w: float
    h: float
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    origin: str = "slide"
    placeholder: tuple[str, str | None] | None = None
    text: TextBody | None = None
    geometry: str | None = None
    adjust: dict[str, float] = field(default_factory=dict)
    custom: Element | None = None
    fill: Color | None = None
    line: Color | None = None
    line_width: float = 1.0
    dash: str = "solid"
    heads: tuple[bool, bool] = (False, False)
    image: str | None = None
    image_external: str | None = None
    crop: tuple[float, float, float, float] | None = None
    opacity: float = 1.0
    video: str | None = None
    table: list[list[TextBody]] | None = None
    graphic: str | None = None
    description: str = ""
    ancestors: tuple[str, ...] = ()
    shadow: bool = False
    gradient: bool = False
    text_color: Color | None = None
    ink: str | None = None  # SVG drawn from an InkML part
    latex: str | None = None  # equation source recovered from an IguanaTeX picture
    latex_points: float | None = None
    review: bool = False
    notes: list[str] = field(default_factory=list)

    @property
    def placeholder_type(self) -> str | None:
        return self.placeholder[0] if self.placeholder else None


# ---------------------------------------------------------------- transforms

Transform = Callable[[float, float, float, float, float, bool, bool], tuple[float, float, float, float, float, bool, bool]]


def _identity(x, y, w, h, rot, fh, fv):
    return x, y, w, h, rot, fh, fv


def _group_transform(xfrm: Element | None, parent: Transform) -> Transform:
    if xfrm is None:
        return parent
    off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
    ch_off, ch_ext = xfrm.find(A + "chOff"), xfrm.find(A + "chExt")
    if off is None or ext is None:
        return parent
    ox, oy = number(off.get("x")), number(off.get("y"))
    ew, eh = number(ext.get("cx")), number(ext.get("cy"))
    cx0 = number(ch_off.get("x")) if ch_off is not None else ox
    cy0 = number(ch_off.get("y")) if ch_off is not None else oy
    cw = number(ch_ext.get("cx")) if ch_ext is not None else ew
    chh = number(ch_ext.get("cy")) if ch_ext is not None else eh
    sx = ew / cw if cw else 1.0
    sy = eh / chh if chh else 1.0
    grot = number(xfrm.get("rot")) / 60000
    gfh, gfv = xfrm.get("flipH") == "1", xfrm.get("flipV") == "1"
    gcx, gcy = ox + ew / 2, oy + eh / 2

    def transform(x, y, w, h, rot, fh, fv):
        nx, ny, nw, nh = ox + (x - cx0) * sx, oy + (y - cy0) * sy, w * sx, h * sy
        cx, cy = nx + nw / 2, ny + nh / 2
        if gfh:
            cx = 2 * gcx - cx
            fh = not fh
            rot = -rot
        if gfv:
            cy = 2 * gcy - cy
            fv = not fv
            rot = -rot
        if grot:
            angle = math.radians(grot)
            dx, dy = cx - gcx, cy - gcy
            cx = gcx + dx * math.cos(angle) - dy * math.sin(angle)
            cy = gcy + dx * math.sin(angle) + dy * math.cos(angle)
            rot += grot
        return parent(cx - nw / 2, cy - nh / 2, nw, nh, rot, fh, fv)

    return transform


# ---------------------------------------------------------------- slide context


class Context:
    """Everything one slide needs to resolve inherited geometry and styles."""

    def __init__(self, package: Package, part: str, layout: str | None, master: str | None,
                 theme: Theme, colors: dict[str, str], default_style: Element | None):
        self.package = package
        self.part = part
        self.layout = layout
        self.master = master
        self.theme = theme
        self.colors = colors
        self.default_style = default_style
        self.master_root = package.xml(master) if master else None
        self.layout_root = package.xml(layout) if layout else None

    def color(self, element: Element | None, placeholder: Color | None = None) -> Color | None:
        return resolve_color(element, self.theme, self.colors, placeholder)

    @property
    def text_color(self) -> Color:
        return self.color(_scheme("tx1")) or Color((0, 0, 0))

    def placeholders(self, root: Element | None) -> list[tuple[str, str | None, Element]]:
        if root is None:
            return []
        found = []
        for shape in root.iter():
            if shape.tag not in (P + "sp", P + "pic", P + "graphicFrame"):
                continue
            ph = shape.find(f".//{P}nvPr/{P}ph")
            if ph is not None:
                found.append((ph.get("type", "obj"), ph.get("idx"), shape))
        return found

    def inherited(self, kind: str, index: str | None) -> list[Element]:
        """Layout then master placeholder shapes that a slide placeholder inherits from."""
        chain: list[Element] = []
        layout_match = None
        layout_items = self.placeholders(self.layout_root)
        if index is not None and index != "0":
            layout_match = next((shape for t, i, shape in layout_items if i == index), None)
        if layout_match is None:
            layout_match = next((shape for t, i, shape in layout_items if t == kind), None)
        if layout_match is not None:
            chain.append(layout_match)
            ph = layout_match.find(f".//{P}nvPr/{P}ph")
            kind = ph.get("type", "obj") if ph is not None else kind
        master_kind = {"ctrTitle": "title", "subTitle": "body", "obj": "body", "pic": "body", "tbl": "body",
                       "chart": "body", "dgm": "body", "media": "body", "clipArt": "body"}.get(kind, kind)
        master_match = next(
            (shape for t, i, shape in self.placeholders(self.master_root) if t == master_kind), None
        )
        if master_match is not None:
            chain.append(master_match)
        return chain

    def text_style(self, kind: str | None) -> Element | None:
        if self.master_root is None:
            return None
        styles = self.master_root.find(P + "txStyles")
        if styles is None or kind is None:
            return None
        if kind in TITLE_TYPES:
            return styles.find(P + "titleStyle")
        if kind in CHROME_TYPES or kind == "ftr":
            return styles.find(P + "otherStyle")
        return styles.find(P + "bodyStyle")


def _scheme(name: str) -> Element:
    element = Element(A + "schemeClr")
    element.set("val", name)
    return element


# ---------------------------------------------------------------- text


def _level_properties(style: Element | None, level: int) -> Element | None:
    if style is None:
        return None
    return style.find(f"{A}lvl{level + 1}pPr")


def _merged_paragraph(chain: list[Element | None]) -> tuple[dict[str, str], Element | None, dict[str, str], Element | None]:
    """Merge paragraph properties and their default run properties, lowest priority first."""
    attributes: dict[str, str] = {}
    bullet: Element | None = None
    run_attributes: dict[str, str] = {}
    run_fill: Element | None = None
    for properties in chain:
        if properties is None:
            continue
        attributes.update(properties.attrib)
        for child in properties:
            name = child.tag.split("}")[-1]
            if name in ("buNone", "buChar", "buAutoNum", "buBlip"):
                bullet = child
        defaults = properties.find(A + "defRPr")
        if defaults is not None:
            run_attributes.update(defaults.attrib)
            fill = defaults.find(A + "solidFill")
            if fill is not None:
                run_fill = fill
    return attributes, bullet, run_attributes, run_fill


class TextReader:
    def __init__(self, context: Context, kind: str | None, inherited: list[Element], base_color: Color | None = None,
                 font_scale: float = 1.0):
        self.context = context
        self.kind = kind
        self.inherited = inherited  # layout, master placeholders
        self.base_color = base_color
        self.font_scale = font_scale
        self.equation_issues: list[str] = []

    def _styles(self, body: Element, level: int) -> list[Element | None]:
        chain: list[Element | None] = [_level_properties(self.context.default_style, level)]
        if self.kind is not None:
            chain.append(_level_properties(self.context.text_style(self.kind), level))
        for shape in reversed(self.inherited):
            chain.append(_level_properties(shape.find(f"{P}txBody/{A}lstStyle"), level))
        chain.append(_level_properties(body.find(A + "lstStyle"), level))
        return chain

    def read(self, body: Element) -> TextBody:
        paragraphs = []
        for element in body.findall(A + "p"):
            properties = element.find(A + "pPr")
            level = int(number(properties.get("lvl") if properties is not None else None))
            level = max(0, min(8, level))
            attributes, bullet, run_defaults, run_fill = _merged_paragraph(self._styles(body, level) + [properties])
            paragraph = Paragraph([], level=level, align=ALIGNMENTS.get(attributes.get("algn", "l"), "left"))
            if bullet is not None:
                name = bullet.tag.split("}")[-1]
                if name == "buChar" or name == "buBlip":
                    paragraph.bullet = "-"
                elif name == "buAutoNum":
                    paragraph.bullet = "1."
                    paragraph.start = int(number(bullet.get("startAt"), 1))
            for child in element:
                name = child.tag.split("}")[-1]
                if name in ("r", "fld"):
                    paragraph.runs.append(self._run(child, run_defaults, run_fill))
                elif name == "br":
                    paragraph.runs.append(Run("break"))
                elif child.tag == A14 + "m":
                    for math_element in child:
                        if math_element.tag in (M + "oMathPara", M + "oMath"):
                            paragraph.runs.append(self._math(math_element, run_defaults, run_fill))
            paragraphs.append(paragraph)
        bodies = [shape.find(f"{P}txBody/{A}bodyPr") for shape in reversed(self.inherited)] + [body.find(A + "bodyPr")]
        insets = [91440.0, 45720.0, 91440.0, 45720.0]
        anchor, wrap, vertical = "t", True, "horz"
        for properties in bodies:
            if properties is None:
                continue
            for index, key in enumerate(("lIns", "tIns", "rIns", "bIns")):
                if properties.get(key) is not None:
                    insets[index] = number(properties.get(key))
            anchor = properties.get("anchor", anchor)
            if properties.get("wrap"):
                wrap = properties.get("wrap") != "none"
            vertical = properties.get("vert", vertical)
        own = body.find(A + "bodyPr")
        autofit = own is not None and own.find(A + "spAutoFit") is not None
        return TextBody(paragraphs, tuple(insets), anchor, wrap, vertical, autofit)  # type: ignore[arg-type]

    def _style(self, run: Run, defaults: dict[str, str], fill: Element | None, element: Element | None) -> Run:
        attributes = dict(defaults)
        if element is not None:
            attributes.update(element.attrib)
            own = element.find(A + "solidFill")
            if own is not None:
                fill = own
            elif element.find(A + "gradFill") is not None:
                stop = element.find(f"{A}gradFill/{A}gsLst/{A}gs")
                fill = stop if stop is not None else fill
        run.size = number(attributes.get("sz"), 1800) / 100 * self.font_scale
        run.bold = attributes.get("b") in ("1", "true")
        run.italic = attributes.get("i") in ("1", "true")
        run.strike = attributes.get("strike", "noStrike") != "noStrike"
        run.baseline = number(attributes.get("baseline")) / 1000
        run.color = self.context.color(fill) if fill is not None else self.base_color
        if element is not None:
            link = element.find(A + "hlinkClick")
            if link is not None:
                target = self.context.package.target(self.context.part, link.get(R + "id"))
                if target is not None and target.external and re.match(r"(?i)^(https?|mailto):", target.target):
                    run.link = target.target
        return run

    def _run(self, element: Element, defaults: dict[str, str], fill: Element | None) -> Run:
        text = "".join(t.text or "" for t in element.iter(A + "t"))
        return self._style(Run("text", text.replace("\t", " ")), defaults, fill, element.find(A + "rPr"))

    def _math(self, element: Element, defaults: dict[str, str], fill: Element | None) -> Run:
        conversion = omml.convert(element)
        if conversion.unknown:
            self.equation_issues.append("unmapped characters " + " ".join(conversion.unknown))
        properties = next(element.iter(A + "rPr"), None)
        return self._style(Run("math", conversion.latex, display=omml.is_display(element)), defaults, fill, properties)


# ---------------------------------------------------------------- markdown


_MD_SPECIAL = re.compile(r"([\\`*_\[\]$~<])")
_LINE_START = re.compile(r"^(\s*)([#>+\-=]|\d+[.)])(?=\s|$)")


def _escape(text: str) -> str:
    return _MD_SPECIAL.sub(r"\\\1", text)


def _escape_tex_text(text: str) -> str:
    replacements = {"\\": r"\textbackslash{}", "{": r"\{", "}": r"\}", "$": r"\$", "%": r"\%",
                    "#": r"\#", "&": r"\&", "_": r"\_", "^": r"\^{}", "~": r"\~{}"}
    return "".join(replacements.get(char, char) for char in text)


def _inline(runs: list[Run], hard_break: str) -> str:
    pieces: list[tuple[tuple, str]] = []  # (style key, markdown fragment) for text runs
    output: list[str] = []

    def flush() -> None:
        merged: list[tuple[tuple, str]] = []
        for key, text in pieces:
            if merged and merged[-1][0] == key:
                merged[-1] = (key, merged[-1][1] + text)
            else:
                merged.append((key, text))
        for (bold, italic, strike, link), text in merged:
            stripped = text.strip()
            if not stripped:
                output.append(" " if text else "")
                continue
            lead = text[: len(text) - len(text.lstrip())]
            trail = text[len(text.rstrip()):]
            core = _escape(stripped)
            if strike:
                core = f"~~{core}~~"
            if bold and italic:
                core = f"***{core}***"
            elif bold:
                core = f"**{core}**"
            elif italic:
                core = f"*{core}*"
            if link:
                core = f"[{core}]({link.replace(')', '%29').replace(' ', '%20')})"
            output.append(lead + core + trail)
        pieces.clear()

    for run in runs:
        if run.kind == "break":
            flush()
            output.append(hard_break)
        elif run.kind == "math":
            flush()
            if run.text:
                latex = (r"\displaystyle " + run.text) if run.display else run.text
                output.append(f"${latex}$")
        elif run.text:
            if abs(run.baseline) > 1 and run.text.strip():
                flush()
                script = "^" if run.baseline > 0 else "_"
                output.append(f"${script}{{\\text{{{_escape_tex_text(run.text.strip())}}}}}$")
            else:
                pieces.append(((run.bold, run.italic, run.strike, run.link), run.text))
    flush()
    line = re.sub(r"[ ]{2,}", " ", "".join(output)).strip()
    return line


def _fragment_suffix(fragment: int | None) -> str:
    return f" {{fragment={fragment}}}" if fragment is not None else ""


def markdown(body: TextBody, *, hard_break: str, fragments: dict[int, int] | None = None) -> str:
    """Render a text body as Quarkfoil Markdown.

    ``hard_break`` is how a PowerPoint line break inside a paragraph is
    written: a plain newline in overlays and shape labels, where source
    newlines are hard breaks, and a trailing backslash in grid cells.
    """
    fragments = fragments or {}
    blocks: list[str] = []
    list_open = False
    pending_blank = 0
    markers: list[tuple[int, int]] = []  # (level, indentation of its content)
    for index, paragraph in enumerate(body.paragraphs):
        fragment = fragments.get(index)
        if paragraph.empty:
            pending_blank += 1
            continue
        separator = "\n\n" + "\n" * max(0, pending_blank - 1) if blocks else ""
        if paragraph.display_math:
            math_run = paragraph.visible_runs[0]
            blocks.append(separator + "\\[\n" + math_run.text + "\n\\]")
            list_open = False
            markers.clear()
            pending_blank = 0
            continue
        line = _inline(paragraph.runs, hard_break)
        if paragraph.bullet:
            while markers and markers[-1][0] >= paragraph.level:
                markers.pop()
            indent = markers[-1][1] if markers else 0
            starts_list = not list_open or not markers or markers[-1][0] < paragraph.level
            if paragraph.bullet == "-":
                marker = "-"
            else:
                # Only the first number of a Markdown list counts.
                marker = f"{paragraph.start if starts_list else 1}."
            markers.append((paragraph.level, indent + len(marker) + 1))
            continuation = "\n" + " " * (indent + len(marker) + 1)
            text = line.replace(hard_break, hard_break.rstrip("\n") + continuation) if hard_break.endswith("\n") else line
            item = " " * indent + marker + " " + text + _fragment_suffix(fragment)
            if list_open and pending_blank == 0:
                blocks.append("\n" + item)
            else:
                blocks.append(separator + item)
            list_open = True
        else:
            line = _LINE_START.sub(lambda match: match.group(1) + "\\" + match.group(2), line)
            blocks.append(separator + line + _fragment_suffix(fragment))
            list_open = False
            markers.clear()
        pending_blank = 0
    return "".join(blocks)


def dominant_size(body: TextBody) -> float | None:
    weights: dict[float, int] = {}
    for run in body.runs:
        size = round(run.size * 2) / 2
        weights[size] = weights.get(size, 0) + max(1, len(run.text.strip()))
    if not weights:
        return None
    return max(weights.items(), key=lambda pair: pair[1])[0]


def dominant_color(body: TextBody) -> Color | None:
    weights: dict[str, tuple[Color, int]] = {}
    for run in body.runs:
        if run.color is None:
            continue
        key = run.color.hex()
        color, weight = weights.get(key, (run.color, 0))
        weights[key] = (color, weight + max(1, len(run.text.strip())))
    if not weights:
        return None
    return max(weights.values(), key=lambda pair: pair[1])[0]


def dominant_alignment(body: TextBody) -> str:
    weights: dict[str, int] = {}
    for paragraph in body.paragraphs:
        if not paragraph.empty:
            weights[paragraph.align] = weights.get(paragraph.align, 0) + 1
    return max(weights.items(), key=lambda pair: pair[1])[0] if weights else "left"


def _em(points: float, points_per_em: float) -> str:
    return f"{points / points_per_em:.2f}".rstrip("0").rstrip(".") + "em"


# ---------------------------------------------------------------- reading shapes


def _xfrm(shape: Element) -> Element | None:
    for path in (f"{P}spPr/{A}xfrm", f"{P}grpSpPr/{A}xfrm", f"{P}xfrm"):
        found = shape.find(path)
        if found is not None:
            return found
    return None


def _non_visual(shape: Element) -> tuple[Element | None, Element | None]:
    for wrapper in ("nvSpPr", "nvPicPr", "nvCxnSpPr", "nvGraphicFramePr", "nvGrpSpPr"):
        container = shape.find(P + wrapper)
        if container is not None:
            return container.find(P + "cNvPr"), container.find(P + "nvPr")
    return None, None


class SlideReader:
    def __init__(self, context: Context, report: "SlideReport"):
        self.context = context
        self.report = report
        self.items: list[Item] = []

    # Shape tree ---------------------------------------------------------

    def read_tree(self, tree: Element, origin: str, transform: Transform = _identity,
                  ancestors: tuple[str, ...] = (), group_fill: Element | None = None,
                  part: str | None = None) -> None:
        for shape in tree:
            tag = shape.tag
            if tag == P + "grpSp":
                identity, _ = _non_visual(shape)
                sid = identity.get("id", "") if identity is not None else ""
                properties = shape.find(P + "grpSpPr")
                fill = _fill_element(properties) if properties is not None else None
                self.read_tree(shape, origin, _group_transform(_xfrm(shape), transform), ancestors + (sid,),
                               fill if fill is not None else group_fill, part)
            elif tag in (P + "contentPart", P14 + "contentPart"):
                item = self.read_ink(shape, origin, transform, ancestors, part or self.context.part)
                if item is not None:
                    self.items.append(item)
            elif tag in (P + "sp", P + "cxnSp", P + "pic", P + "graphicFrame"):
                try:
                    item = self.read_shape(shape, origin, transform, ancestors, group_fill, part or self.context.part)
                except (ValueError, KeyError, TypeError, ZeroDivisionError) as error:  # pragma: no cover - defensive
                    identity, _ = _non_visual(shape)
                    name = identity.get("name", "") if identity is not None else ""
                    self.report.warn(f"Skipped object {name!r} that could not be read: {error}")
                    continue
                if item is not None:
                    self.items.append(item)

    def read_ink(self, shape: Element, origin: str, transform: Transform, ancestors: tuple[str, ...],
                 part: str) -> Item | None:
        """Pen or highlighter strokes, drawn from their InkML part."""
        # PowerPoint writes p:contentPart with p14 children; accept either namespace.
        def child(parent: Element | None, name: str) -> Element | None:
            if parent is None:
                return None
            found = parent.find(P14 + name)
            return found if found is not None else parent.find(P + name)

        identity = child(child(shape, "nvContentPartPr"), "cNvPr")
        sid = identity.get("id", "0") if identity is not None else "0"
        name = identity.get("name", "") if identity is not None else ""
        if identity is not None and identity.get("hidden") in ("1", "true"):
            return None
        xfrm = child(shape, "xfrm")
        off = xfrm.find(A + "off") if xfrm is not None else None
        ext = xfrm.find(A + "ext") if xfrm is not None else None
        if off is None or ext is None:
            self.report.warn(f"Skipped ink {name!r} without a position")
            return None
        x, y, w, h, rot, fh, fv = transform(
            number(off.get("x")), number(off.get("y")), number(ext.get("cx")), number(ext.get("cy")),
            number(xfrm.get("rot")) / 60000, xfrm.get("flipH") == "1", xfrm.get("flipV") == "1",
        )
        item = Item(sid, name, "ink", x, y, w, h, rotation=rot % 360, flip_h=fh, flip_v=fv, origin=origin,
                    ancestors=ancestors)
        relationship = self.context.package.target(part, shape.get(R + "id"))
        if relationship is None or relationship.external or not self.context.package.has(relationship.target):
            item.notes.append("ink strokes missing from the package")
            return item
        try:
            ink = inkml.read(self.context.package.xml(relationship.target))
        except (ValueError, KeyError) as error:
            item.notes.append(f"ink could not be read: {error}")
            return item
        document, margin = inkml.svg(ink, fh, fv)
        left, top, right, bottom = ink.bounds()
        # The frame holds the stroke points; the pen reaches half its width beyond.
        sx = item.w / (right - left) if right > left else 360.0
        sy = item.h / (bottom - top) if bottom > top else 360.0
        item.x, item.w = item.x - margin * sx, item.w + 2 * margin * sx
        item.y, item.h = item.y - margin * sy, item.h + 2 * margin * sy
        item.ink = document
        return item

    def read_shape(self, shape: Element, origin: str, transform: Transform, ancestors: tuple[str, ...],
                   group_fill: Element | None, part: str) -> Item | None:
        identity, non_visual = _non_visual(shape)
        sid = identity.get("id", "0") if identity is not None else "0"
        name = identity.get("name", "") if identity is not None else ""
        description = (identity.get("descr", "") if identity is not None else "").strip()
        if identity is not None and identity.get("hidden") in ("1", "true"):
            return None
        ph = non_visual.find(P + "ph") if non_visual is not None else None
        placeholder = (ph.get("type", "obj"), ph.get("idx")) if ph is not None else None
        if origin != "slide" and placeholder is not None:
            return None  # Template placeholders show only through slides that use them.
        inherited = self.context.inherited(*placeholder) if placeholder else []
        xfrm = _xfrm(shape)
        if xfrm is None or xfrm.find(A + "off") is None:
            xfrm = next((_xfrm(parent) for parent in inherited if _xfrm(parent) is not None
                         and _xfrm(parent).find(A + "off") is not None), None)
        if xfrm is None:
            if placeholder and placeholder[0] in CHROME_TYPES | {"ftr"}:
                return None
            x = y = 0.0
            w, h = float(self.context.package_width), float(self.context.package_height)  # type: ignore[attr-defined]
            rot, fh, fv = 0.0, False, False
        else:
            off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
            x, y = number(off.get("x") if off is not None else None), number(off.get("y") if off is not None else None)
            w, h = number(ext.get("cx") if ext is not None else None), number(ext.get("cy") if ext is not None else None)
            rot = number(xfrm.get("rot")) / 60000
            fh, fv = xfrm.get("flipH") == "1", xfrm.get("flipV") == "1"
        x, y, w, h, rot, fh, fv = transform(x, y, w, h, rot, fh, fv)
        item = Item(sid, name, "shape", x, y, w, h, rotation=rot % 360, flip_h=fh, flip_v=fv, origin=origin,
                    placeholder=placeholder, description=description, ancestors=ancestors)
        if shape.tag == P + "pic":
            self._picture(shape, item, part, non_visual)
            return item
        if shape.tag == P + "graphicFrame":
            self._graphic(shape, item, part, transform, ancestors)
            return item if item.kind != "skip" else None
        properties = shape.find(P + "spPr")
        style = shape.find(P + "style")
        self._geometry(properties, item)
        self._appearance(properties, style, item, group_fill, part)
        if item.kind == "picture":
            return item
        body = shape.find(P + "txBody")
        if body is not None:
            font_scale = 1.0
            autofit = body.find(f"{A}bodyPr/{A}normAutofit")
            if autofit is not None and autofit.get("fontScale"):
                font_scale = number(autofit.get("fontScale"), 100000) / 100000
            base_color = None
            if style is not None:
                font_reference = style.find(A + "fontRef")
                if font_reference is not None:
                    base_color = self.context.color(font_reference)
            kind = placeholder[0] if placeholder else None
            reader = TextReader(self.context, kind, inherited, base_color, font_scale)
            item.text = reader.read(body)
            for issue in reader.equation_issues:
                item.notes.append("equation: " + issue)
        if item.kind == "shape" and item.geometry in LINE_GEOMETRIES | BENT_CONNECTORS | CURVED_CONNECTORS:
            item.kind = "line"
        elif item.kind == "shape" and item.custom is not None:
            item.kind = "custom"
        elif item.kind == "shape" and item.fill is None and item.line is None and item.geometry in ("rect", None):
            item.kind = "text"
        return item

    def _geometry(self, properties: Element | None, item: Item) -> None:
        if properties is None:
            return
        preset = properties.find(A + "prstGeom")
        if preset is not None:
            item.geometry = preset.get("prst", "rect")
            for guide in preset.iterfind(f"{A}avLst/{A}gd"):
                match = re.match(r"val\s+(-?\d+)", guide.get("fmla", ""))
                if match:
                    item.adjust[guide.get("name", "")] = float(match.group(1))
        custom = properties.find(A + "custGeom")
        if custom is not None:
            drawable = any(len(path) for path in custom.iterfind(f"{A}pathLst/{A}path"))
            # An empty path is how some converters save a plain text box.
            item.geometry = "custom" if drawable else "rect"
            item.custom = custom if drawable else None

    def _appearance(self, properties: Element | None, style: Element | None, item: Item,
                    group_fill: Element | None, part: str) -> None:
        fill_element = _fill_element(properties) if properties is not None else None
        if fill_element is not None and fill_element.tag == A + "grpFill":
            fill_element = group_fill
        reference_color = None
        if style is not None:
            reference = style.find(A + "fillRef")
            if reference is not None and int(number(reference.get("idx"))) > 0:
                reference_color = self.context.color(reference)
        if fill_element is None:
            item.fill = reference_color
        else:
            name = fill_element.tag.split("}")[-1]
            if name == "solidFill":
                item.fill = self.context.color(fill_element, reference_color)
            elif name == "gradFill":
                stop = fill_element.find(f"{A}gsLst/{A}gs")
                item.fill = self.context.color(stop, reference_color) if stop is not None else None
                item.gradient = True
            elif name == "pattFill":
                item.fill = self.context.color(fill_element.find(A + "fgClr"), reference_color)
                item.notes.append("pattern fill drawn as its foreground color")
            elif name == "blipFill":
                self._blip(fill_element, item, part)
                item.kind = "picture"
            else:
                item.fill = None
        line = properties.find(A + "ln") if properties is not None else None
        line_reference = style.find(A + "lnRef") if style is not None else None
        reference_index = int(number(line_reference.get("idx"))) if line_reference is not None else 0
        reference_line = self.context.color(line_reference) if reference_index > 0 else None
        width = None
        if reference_index > 0 and self.context.theme.line_widths:
            width = self.context.theme.line_widths[min(reference_index, len(self.context.theme.line_widths)) - 1]
        item.line = reference_line
        if line is not None:
            if line.get("w"):
                width = number(line.get("w"))
            if line.find(A + "noFill") is not None:
                item.line = None
            elif line.find(A + "solidFill") is not None:
                item.line = self.context.color(line.find(A + "solidFill"), reference_line)
            elif line.find(A + "gradFill") is not None:
                stop = line.find(f"{A}gradFill/{A}gsLst/{A}gs")
                item.line = self.context.color(stop, reference_line) if stop is not None else reference_line
            dash = line.find(A + "prstDash")
            if dash is not None:
                item.dash = DASHES.get(dash.get("val", "solid"), "dash")
            if line.find(A + "custDash") is not None:
                item.dash = "dash"
            head, tail = line.find(A + "headEnd"), line.find(A + "tailEnd")
            item.heads = (
                head is not None and head.get("type", "none") != "none",
                tail is not None and tail.get("type", "none") != "none",
            )
        item.line_width = emu_to_px(width if width is not None else 9525)
        effects = properties.find(A + "effectLst") if properties is not None else None
        item.shadow = effects is not None and effects.find(A + "outerShdw") is not None

    def _blip(self, fill: Element, item: Item, part: str) -> None:
        blip = fill.find(A + "blip")
        if blip is None:
            return
        svg = blip.find(f"{A}extLst/{A}ext/{ASVG}svgBlip")
        for candidate in ((svg.get(R + "embed") if svg is not None else None), blip.get(R + "embed")):
            relationship = self.context.package.target(part, candidate)
            if relationship is not None and not relationship.external and self.context.package.has(relationship.target):
                item.image = relationship.target
                break
        if item.image is None:
            linked = self.context.package.target(part, blip.get(R + "link"))
            if linked is not None:
                item.image_external = linked.target
        alpha = blip.find(A + "alphaModFix")
        if alpha is not None:
            item.opacity = number(alpha.get("amt"), 100000) / 100000
        rect = fill.find(A + "srcRect")
        if rect is not None:
            crop = tuple(number(rect.get(key)) / 100000 for key in ("l", "t", "r", "b"))
            if any(abs(value) > 0.001 for value in crop):
                item.crop = crop  # type: ignore[assignment]

    def _picture(self, shape: Element, item: Item, part: str, non_visual: Element | None) -> None:
        item.kind = "picture"
        fill = shape.find(P + "blipFill")
        if fill is not None:
            self._blip(fill, item, part)
        properties = shape.find(P + "spPr")
        if properties is not None:
            self._geometry(properties, item)
            line = properties.find(A + "ln")
            if line is not None and line.find(A + "solidFill") is not None:
                item.line = self.context.color(line.find(A + "solidFill"))
                item.line_width = emu_to_px(number(line.get("w"), 9525))
        if non_visual is not None and item.image:
            self._iguanatex(non_visual, item, part)
        if non_visual is not None:
            media = non_visual.find(f"{P}extLst/{P}ext/{P14}media")
            video = non_visual.find(A + "videoFile")
            audio = non_visual.find(A + "audioFile")
            if audio is not None:
                item.kind = "audio"
            elif media is not None or video is not None:
                item.kind = "video"
                for rid in ((media.get(R + "embed") if media is not None else None),
                            (video.get(R + "link") if video is not None else None)):
                    relationship = self.context.package.target(part, rid)
                    if relationship is None:
                        continue
                    if relationship.external:
                        item.image_external = item.image_external or relationship.target
                        continue
                    if self.context.package.has(relationship.target):
                        item.video = relationship.target
                        break

    def _iguanatex(self, non_visual: Element, item: Item, part: str) -> None:
        """Recover the LaTeX source IguanaTeX keeps in a picture's tags."""
        tags: dict[str, str] = {}
        for reference in non_visual.iterfind(f"{P}custDataLst/{P}tags"):
            relationship = self.context.package.target(part, reference.get(R + "id"))
            if relationship is None or relationship.external or not self.context.package.has(relationship.target):
                continue
            for tag in self.context.package.xml(relationship.target).iter(P + "tag"):
                tags[tag.get("name", "").upper()] = tag.get("val", "")
        source = tags.get("LATEXADDIN")
        if not source:
            return
        latex, notes = iguanatex_latex(source)
        if latex is None:
            item.notes.extend(notes)
            item.review = True
            return
        item.latex = latex
        item.notes.extend(notes)
        base = 10.0
        option = re.search(r"\\documentclass\[[^\]]*?(\d+)pt", source)
        if option:
            base = float(option.group(1))
        natural = _picture_height_points(self.context.package.read(item.image), tags.get("OUTPUTDPI"))  # type: ignore[arg-type]
        points = None
        if natural:
            # The picture shows the equation at its real size; KaTeX draws
            # math 1.21 times larger than the surrounding font.
            points = base * (item.h / 12700) / natural / KATEX_SCALE
        if points is None or not 4 <= points <= 200:
            try:
                points = float(tags.get("IGUANATEXSIZE", "").replace(",", "."))
            except ValueError:
                points = None
        item.latex_points = points

    def _graphic(self, shape: Element, item: Item, part: str, transform: Transform, ancestors: tuple[str, ...]) -> None:
        data = shape.find(f"{A}graphic/{A}graphicData")
        uri = data.get("uri", "") if data is not None else ""
        item.graphic = uri
        if uri.endswith("/table") and data is not None:
            table = data.find(A + "tbl")
            item.kind = "table"
            item.table = []
            merged = False
            for row in table.findall(A + "tr") if table is not None else []:
                cells = []
                for cell in row.findall(A + "tc"):
                    if cell.get("hMerge") == "1" or cell.get("vMerge") == "1":
                        merged = True
                    if cell.get("gridSpan") or cell.get("rowSpan"):
                        merged = True
                    body = cell.find(A + "txBody")
                    reader = TextReader(self.context, None, [])
                    cells.append(reader.read(body) if body is not None else TextBody([]))
                item.table.append(cells)
            if merged:
                item.notes.append("merged table cells were split; Markdown tables cannot merge cells")
            return
        if uri.endswith("/ole") and data is not None:
            picture = next(data.iter(P + "pic"), None)
            item.kind = "picture"
            if picture is not None:
                fill = picture.find(P + "blipFill")
                if fill is not None:
                    self._blip(fill, item, part)
            program = next((ole.get("progId", "") for ole in data.iter(P + "oleObj")), "")
            if program.lower().startswith(("equation.", "mathtype")):
                item.review = True
                item.notes.append(f"equation object ({program}) imported as its preview picture; retype it as LaTeX")
            else:
                item.notes.append(f"embedded OLE object ({program or 'unknown program'}) imported as its preview picture")
            return
        if uri.endswith("/diagram"):
            drawing = self._diagram_drawing(data, part)
            if drawing is not None:
                frame = _xfrm(shape)
                offset = Element(A + "xfrm")
                if frame is not None:
                    off, ext = frame.find(A + "off"), frame.find(A + "ext")
                    if off is not None and ext is not None:
                        offset.append(_copy(off, "off"))
                        offset.append(_copy(ext, "ext"))
                        child_off = Element(A + "chOff")
                        child_off.set("x", "0")
                        child_off.set("y", "0")
                        child_ext = _copy(ext, "chExt")
                        offset.append(child_off)
                        offset.append(child_ext)
                tree = drawing[0]
                before = len(self.items)
                self.read_tree(_as_presentation(tree), item.origin, _group_transform(offset, transform),
                               ancestors + (item.sid,), part=part)
                for added in self.items[before:]:
                    added.notes.append("part of a SmartArt diagram, flattened into shapes")
                item.kind = "skip"
                return
            item.kind = "graphic"
            item.notes.append("SmartArt diagram without a drawing: not imported")
            return
        item.kind = "graphic"
        if uri.endswith("/chart"):
            item.notes.append("chart not imported; its data is in the PowerPoint file")
        else:
            item.notes.append(f"unsupported graphic frame ({uri.rsplit('/', 1)[-1] or 'unknown'})")

    def _diagram_drawing(self, data: Element | None, part: str) -> list[Element] | None:
        if data is None:
            return None
        ids = next(data.iter("{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"), None)
        if ids is None:
            return None
        model = self.context.package.target(part, ids.get(R + "dm"))
        if model is None or model.external:
            return None
        root = self.context.package.xml(model.target)
        for extension in root.iter():
            if extension.tag.endswith("}dataModelExt") and extension.get("relId"):
                drawing = self.context.package.target(part, extension.get("relId"))
                if drawing is not None and not drawing.external and self.context.package.has(drawing.target):
                    tree = self.context.package.xml(drawing.target).find(
                        "{http://schemas.microsoft.com/office/drawing/2008/diagram}spTree")
                    if tree is not None:
                        return [tree]
        return None


def _copy(element: Element, name: str) -> Element:
    copy = Element(A + name)
    for key, value in element.attrib.items():
        copy.set(key, value)
    return copy


def _as_presentation(tree: Element) -> Element:
    """Rename a SmartArt drawing's dsp: elements to their p: equivalents."""
    dsp = "{http://schemas.microsoft.com/office/drawing/2008/diagram}"
    mapping = {"sp": "sp", "grpSp": "grpSp", "spPr": "spPr", "grpSpPr": "grpSpPr", "txBody": "txBody",
               "style": "style", "nvSpPr": "nvSpPr", "nvGrpSpPr": "nvGrpSpPr", "cNvPr": "cNvPr",
               "cNvSpPr": "cNvSpPr", "cNvGrpSpPr": "cNvGrpSpPr"}

    def convert(element: Element) -> Element:
        tag = element.tag
        if tag.startswith(dsp) and tag[len(dsp):] in mapping:
            tag = P + mapping[tag[len(dsp):]]
        copy = Element(tag, dict(element.attrib))
        copy.text = element.text
        for child in element:
            copy.append(convert(child))
        if tag in (P + "nvSpPr", P + "nvGrpSpPr") and copy.find(P + "nvPr") is None:
            copy.append(Element(P + "nvPr"))
        return copy

    result = convert(tree)
    # A drawing shape keeps its text transform separate; the shape box is close enough.
    return result


def _fill_element(properties: Element) -> Element | None:
    for child in properties:
        if child.tag in (A + "noFill", A + "solidFill", A + "gradFill", A + "blipFill", A + "pattFill", A + "grpFill"):
            return child
    return None


# ---------------------------------------------------------------- animations


def animations(slide: Element) -> tuple[dict[str, int], dict[tuple[str, int], int], list[str]]:
    """Map entrance animations of the main click sequence to fragment indices."""
    shapes: dict[str, int] = {}
    paragraphs: dict[tuple[str, int], int] = {}
    notes: list[str] = []
    timing = slide.find(P + "timing")
    if timing is None:
        return shapes, paragraphs, notes
    main = next((node for node in timing.iter(P + "cTn") if node.get("nodeType") == "mainSeq"), None)
    if main is None:
        return shapes, paragraphs, notes
    sequence = main.find(P + "childTnLst")
    counter = -1
    for click in sequence.findall(P + "par") if sequence is not None else []:
        effects = [node for node in click.iter(P + "cTn") if node.get("presetClass")]
        for position, effect in enumerate(effects):
            if effect.get("nodeType") == "clickEffect":
                counter += 1
            elif position == 0 and counter < 0 and effect.get("nodeType") in ("withEffect", "afterEffect"):
                pass  # Plays when the slide opens: the object is simply visible.
            kind = effect.get("presetClass")
            for target in effect.iter(P + "spTgt"):
                spid = target.get("spid", "")
                text_range = target.find(f"{P}txEl/{P}pRg")
                if kind == "entr":
                    if counter < 0:
                        continue
                    if text_range is not None:
                        for index in range(int(number(text_range.get("st"))), int(number(text_range.get("end"))) + 1):
                            paragraphs.setdefault((spid, index), counter)
                    else:
                        shapes.setdefault(spid, counter)
                elif kind == "exit":
                    message = f"exit animation on object {spid} dropped: fragments only reveal"
                    if message not in notes:
                        notes.append(message)
                elif kind == "path":
                    message = f"motion path on object {spid} dropped"
                    if message not in notes:
                        notes.append(message)
    return shapes, paragraphs, notes


# ---------------------------------------------------------------- report


@dataclass
class ObjectReport:
    id: str
    source: str
    kind: str
    fidelity: str  # exact, approximate, review, dropped
    notes: list[str] = field(default_factory=list)

    def as_dict(self) -> dict[str, object]:
        result: dict[str, object] = {"id": self.id, "source": self.source, "kind": self.kind, "fidelity": self.fidelity}
        if self.notes:
            result["notes"] = self.notes
        return result


@dataclass
class SlideReport:
    number: int
    source: int
    title: str = ""
    layout: str = ""
    reason: str = ""
    hidden: bool = False
    objects: list[ObjectReport] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def warn(self, message: str) -> None:
        if message not in self.warnings:
            self.warnings.append(message)

    def add(self, identifier: str, item: Item, kind: str, fidelity: str, notes: list[str] | None = None) -> None:
        all_notes = list(dict.fromkeys(item.notes + (notes or [])))
        if fidelity == "exact" and all_notes:
            fidelity = "approximate"
        source = item.name or f"object {item.sid}"
        if item.origin != "slide":
            source += f" (from the slide {item.origin})"
        self.objects.append(ObjectReport(identifier, source, kind, fidelity, all_notes))

    def as_dict(self) -> dict[str, object]:
        result: dict[str, object] = {
            "slide": self.number, "source_slide": self.source, "title": self.title,
            "layout": self.layout, "layout_reason": self.reason,
        }
        if self.hidden:
            result["hidden"] = True
        result["objects"] = [entry.as_dict() for entry in self.objects]
        if self.warnings:
            result["warnings"] = self.warnings
        return result


# ---------------------------------------------------------------- custom geometry


def _guides(geometry: Element, width: float, height: float) -> dict[str, float]:
    values: dict[str, float] = {
        "w": width, "h": height, "l": 0.0, "t": 0.0, "r": width, "b": height, "wd2": width / 2,
        "hd2": height / 2, "wd4": width / 4, "hd4": height / 4, "wd8": width / 8, "hd8": height / 8,
        "hc": width / 2, "vc": height / 2, "ss": min(width, height), "ls": max(width, height),
        "ssd2": min(width, height) / 2, "ssd4": min(width, height) / 4, "ssd8": min(width, height) / 8,
        "cd2": 10800000.0, "cd4": 5400000.0, "cd8": 2700000.0, "3cd4": 16200000.0, "3cd8": 8100000.0,
        "5cd8": 13500000.0, "7cd8": 18900000.0,
    }

    def value(token: str) -> float:
        if token in values:
            return values[token]
        return number(token)

    def angle(token: str) -> float:
        return math.radians(value(token) / 60000)

    for section in ("avLst", "gdLst"):
        for guide in geometry.iterfind(f"{A}{section}/{A}gd"):
            parts = guide.get("fmla", "").split()
            if not parts:
                continue
            op, raw = parts[0], parts[1:]
            try:
                if op == "val":
                    result = value(raw[0])
                elif op == "*/":
                    result = value(raw[0]) * value(raw[1]) / value(raw[2])
                elif op == "+-":
                    result = value(raw[0]) + value(raw[1]) - value(raw[2])
                elif op == "+/":
                    result = (value(raw[0]) + value(raw[1])) / value(raw[2])
                elif op == "?:":
                    result = value(raw[1]) if value(raw[0]) > 0 else value(raw[2])
                elif op == "abs":
                    result = abs(value(raw[0]))
                elif op == "at2":
                    result = math.degrees(math.atan2(value(raw[1]), value(raw[0]))) * 60000
                elif op == "cat2":
                    result = value(raw[0]) * math.cos(math.atan2(value(raw[2]), value(raw[1])))
                elif op == "sat2":
                    result = value(raw[0]) * math.sin(math.atan2(value(raw[2]), value(raw[1])))
                elif op == "cos":
                    result = value(raw[0]) * math.cos(angle(raw[1]))
                elif op == "sin":
                    result = value(raw[0]) * math.sin(angle(raw[1]))
                elif op == "tan":
                    result = value(raw[0]) * math.tan(angle(raw[1]))
                elif op == "max":
                    result = max(value(raw[0]), value(raw[1]))
                elif op == "min":
                    result = min(value(raw[0]), value(raw[1]))
                elif op == "mod":
                    result = math.sqrt(value(raw[0]) ** 2 + value(raw[1]) ** 2 + value(raw[2]) ** 2)
                elif op == "pin":
                    result = min(max(value(raw[1]), value(raw[0])), value(raw[2]))
                elif op == "sqrt":
                    result = math.sqrt(max(0.0, value(raw[0])))
                else:
                    continue
            except (IndexError, ZeroDivisionError, ValueError):
                continue
            values[guide.get("name", "")] = result
    return values


def custom_svg(item: Item, width_px: float, height_px: float) -> str | None:
    """Draw a custom geometry as a standalone SVG sized to its box."""
    geometry = item.custom
    if geometry is None:
        return None
    paths = []
    for path in geometry.iterfind(f"{A}pathLst/{A}path"):
        pw = number(path.get("w"), item.w) or item.w or 1
        ph = number(path.get("h"), item.h) or item.h or 1
        guides = _guides(geometry, pw, ph)

        def point(element: Element) -> tuple[float, float]:
            px, py = element.get("x", "0"), element.get("y", "0")
            vx = guides[px] if px in guides else number(px)
            vy = guides[py] if py in guides else number(py)
            return vx / pw * width_px, vy / ph * height_px

        commands: list[str] = []
        current = (0.0, 0.0)
        for command in path:
            name = command.tag.split("}")[-1]
            points = [point(pt) for pt in command.findall(A + "pt")]
            if name == "moveTo" and points:
                current = points[0]
                commands.append(f"M{current[0]:.2f} {current[1]:.2f}")
            elif name == "lnTo" and points:
                current = points[0]
                commands.append(f"L{current[0]:.2f} {current[1]:.2f}")
            elif name == "cubicBezTo" and len(points) == 3:
                commands.append("C" + " ".join(f"{x:.2f} {y:.2f}" for x, y in points))
                current = points[2]
            elif name == "quadBezTo" and len(points) == 2:
                commands.append("Q" + " ".join(f"{x:.2f} {y:.2f}" for x, y in points))
                current = points[1]
            elif name == "arcTo":
                def guide(key: str) -> float:
                    raw = command.get(key, "0")
                    return guides[raw] if raw in guides else number(raw)
                rx = guide("wR") / pw * width_px
                ry = guide("hR") / ph * height_px
                start = math.radians(guide("stAng") / 60000)
                swing = math.radians(guide("swAng") / 60000)
                if rx <= 0 or ry <= 0:
                    continue

                def parametric(angle: float) -> float:
                    return math.atan2(rx * math.sin(angle), ry * math.cos(angle))

                t0 = parametric(start)
                cx, cy = current[0] - rx * math.cos(t0), current[1] - ry * math.sin(t0)
                steps = 2 if abs(swing) >= math.radians(359) else 1
                for step in range(1, steps + 1):
                    t1 = parametric(start + swing * step / steps)
                    end = (cx + rx * math.cos(t1), cy + ry * math.sin(t1))
                    large = 1 if abs(swing / steps) > math.pi else 0
                    sweep = 1 if swing > 0 else 0
                    commands.append(f"A{rx:.2f} {ry:.2f} 0 {large} {sweep} {end[0]:.2f} {end[1]:.2f}")
                    current = end
            elif name == "close":
                commands.append("Z")
        if not commands:
            continue
        filled = path.get("fill", "norm") != "none" and item.fill is not None
        stroked = path.get("stroke", "1") not in ("0", "false") and item.line is not None
        fill = item.fill.hex() if filled and item.fill else "none"
        stroke = item.line.hex() if stroked and item.line else "none"
        dash = {"dash": f' stroke-dasharray="{item.line_width * 4:.1f} {item.line_width * 3:.1f}"',
                "dash-dot": f' stroke-dasharray="{item.line_width * 4:.1f} {item.line_width * 2:.1f} {item.line_width:.1f} {item.line_width * 2:.1f}"',
                "dotted": f' stroke-dasharray="{item.line_width:.1f} {item.line_width * 2:.1f}"'}.get(item.dash, "")
        markers = ""
        if stroked and item.heads[0]:
            markers += ' marker-start="url(#head)"'
        if stroked and item.heads[1]:
            markers += ' marker-end="url(#head)"'
        paths.append(
            f'<path d="{" ".join(commands)}" fill="{fill}" stroke="{stroke}" '
            f'stroke-width="{item.line_width:.2f}" stroke-linejoin="round"{dash}{markers}/>'
        )
    if not paths:
        return None
    transform = ""
    if item.flip_h or item.flip_v:
        sx, sy = (-1 if item.flip_h else 1), (-1 if item.flip_v else 1)
        transform = f' transform="translate({width_px if item.flip_h else 0:.2f} {height_px if item.flip_v else 0:.2f}) scale({sx} {sy})"'
    head_color = item.line.hex() if item.line else "#000000"
    definitions = ""
    if any(item.heads):
        definitions = (
            '<defs><marker id="head" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" '
            f'orient="auto-start-reverse" markerUnits="strokeWidth"><path d="M0 0 L10 5 L0 10 Z" fill="{head_color}"/></marker></defs>'
        )
    margin = item.line_width * 4 if any(item.heads) else item.line_width
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width_px + 2 * margin:.2f}" height="{height_px + 2 * margin:.2f}" '
        f'viewBox="{-margin:.2f} {-margin:.2f} {width_px + 2 * margin:.2f} {height_px + 2 * margin:.2f}">'
        f"{definitions}<g{transform}>{''.join(paths)}</g></svg>\n"
    )


def _polygon(item: Item) -> list[tuple[float, float]] | None:
    """Vertices of a polygonal preset shape, in EMU within its box (ECMA-376 presets)."""
    w, h = item.w, item.h
    ss = min(w, h)

    def adj(name: str, default: float) -> float:
        return item.adjust.get(name, default) / 100000

    geometry = item.geometry
    if geometry == "rtTriangle":
        return [(0, 0), (0, h), (w, h)]
    if geometry == "parallelogram":
        x = ss * adj("adj", 25000)
        return [(x, 0), (w, 0), (w - x, h), (0, h)]
    if geometry == "trapezoid":
        x = ss * adj("adj", 25000)
        return [(0, h), (x, 0), (w - x, 0), (w, h)]
    if geometry == "homePlate":
        x = w - ss * adj("adj", 50000)
        return [(0, 0), (x, 0), (w, h / 2), (x, h), (0, h)]
    if geometry == "chevron":
        x = ss * adj("adj", 50000)
        return [(0, 0), (w - x, 0), (w, h / 2), (w - x, h), (0, h), (x, h / 2)]
    if geometry == "pentagon":
        return [(w / 2, 0), (w, 0.382 * h), (0.809 * w, h), (0.191 * w, h), (0, 0.382 * h)]
    if geometry == "octagon":
        x = ss * adj("adj", 29289)
        return [(x, 0), (w - x, 0), (w, x), (w, h - x), (w - x, h), (x, h), (0, h - x), (0, x)]
    if geometry in ("rightArrow", "stripedRightArrow", "notchedRightArrow", "leftArrow"):
        dy = h * adj("adj1", 50000) / 2
        x = w - ss * adj("adj2", 50000)
        points = [(0, h / 2 - dy), (x, h / 2 - dy), (x, 0), (w, h / 2), (x, h), (x, h / 2 + dy), (0, h / 2 + dy)]
        return [(w - px, py) for px, py in points] if geometry == "leftArrow" else points
    if geometry in ("upArrow", "downArrow"):
        dx = w * adj("adj1", 50000) / 2
        y = ss * adj("adj2", 50000)
        points = [(w / 2 - dx, h), (w / 2 - dx, y), (0, y), (w / 2, 0), (w, y), (w / 2 + dx, y), (w / 2 + dx, h)]
        return [(px, h - py) for px, py in points] if geometry == "downArrow" else points
    if geometry == "leftRightArrow":
        dy = h * adj("adj1", 50000) / 2
        x = ss * adj("adj2", 50000)
        return [(0, h / 2), (x, 0), (x, h / 2 - dy), (w - x, h / 2 - dy), (w - x, 0), (w, h / 2),
                (w - x, h), (w - x, h / 2 + dy), (x, h / 2 + dy), (x, h)]
    if geometry == "upDownArrow":
        dx = w * adj("adj1", 50000) / 2
        y = ss * adj("adj2", 50000)
        return [(w / 2, 0), (w, y), (w / 2 + dx, y), (w / 2 + dx, h - y), (w, h - y), (w / 2, h),
                (0, h - y), (w / 2 - dx, h - y), (w / 2 - dx, y), (0, y)]
    return None


POLYGON_PRESETS = frozenset((
    "rtTriangle", "parallelogram", "trapezoid", "homePlate", "chevron", "pentagon", "octagon", "rightArrow",
    "stripedRightArrow", "notchedRightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow", "upDownArrow",
))
CURVED_ARROWS = frozenset(("curvedLeftArrow", "curvedRightArrow", "curvedUpArrow", "curvedDownArrow", "blockArc"))


def _polygon_geometry(item: Item, points: list[tuple[float, float]]) -> Element:
    geometry = Element(A + "custGeom")
    path_list = Element(A + "pathLst")
    path = Element(A + "path", {"w": str(item.w or 1), "h": str(item.h or 1)})
    for index, (x, y) in enumerate(points):
        command = Element(A + ("moveTo" if index == 0 else "lnTo"))
        command.append(Element(A + "pt", {"x": f"{x:.0f}", "y": f"{y:.0f}"}))
        path.append(command)
    path.append(Element(A + "close"))
    path_list.append(path)
    geometry.append(path_list)
    return geometry


def _curved_arrow(item: Item) -> tuple[tuple[float, float, float, float], float, float, str, float]:
    """A native arc approximating a curved block arrow: box (EMU), angles, heads, thickness share."""
    x, y, w, h = item.x, item.y, item.w, item.h
    geometry = item.geometry
    if geometry == "blockArc":
        thickness = min(w, h) * item.adjust.get("adj3", 25000) / 100000
        box = (x + thickness / 2, y + thickness / 2, w - thickness, h - thickness)
        start, end = item.adjust.get("adj1", 10800000) / 60000, item.adjust.get("adj2", 0) / 60000
        heads = "none"
    elif geometry == "curvedLeftArrow":
        box, start, end, heads = (x - w, y, 2 * w, h), 270.0, 90.0, "end"
    elif geometry == "curvedRightArrow":
        box, start, end, heads = (x, y, 2 * w, h), 90.0, 270.0, "start"
    elif geometry == "curvedDownArrow":
        box, start, end, heads = (x, y, w, 2 * h), 180.0, 0.0, "end"
    else:  # curvedUpArrow
        box, start, end, heads = (x, y - h, w, 2 * h), 0.0, 180.0, "start"
    swap = {"start": "end", "end": "start"}
    bx, by, bw, bh = box
    if item.flip_h:
        bx = 2 * x + w - bx - bw
        start, end = 180 - end, 180 - start
        heads = swap.get(heads, heads)
    if item.flip_v:
        by = 2 * y + h - by - bh
        start, end = -end, -start
        heads = swap.get(heads, heads)
    share = item.adjust.get("adj3", 25000) / 100000 if geometry == "blockArc" else 1 / 9
    return (bx, by, bw, bh), start % 360, end % 360, heads, share


def _curved_connector(item: Item) -> Element:
    """Custom geometry equivalent to a curved connector preset."""
    adjust = item.adjust.get("adj1", 50000)
    geometry = Element(A + "custGeom")
    path_list = Element(A + "pathLst")
    path = Element(A + "path", {"w": str(item.w or 1), "h": str(item.h or 1), "fill": "none"})
    w, h = item.w or 1, item.h or 1
    x2 = w * adjust / 100000

    def add(name: str, *points: tuple[float, float]) -> None:
        command = Element(A + name)
        for x, y in points:
            command.append(Element(A + "pt", {"x": f"{x:.0f}", "y": f"{y:.0f}"}))
        path.append(command)

    add("moveTo", (0, 0))
    if item.geometry == "curvedConnector2":
        add("cubicBezTo", (w / 2, 0), (w, h / 2), (w, h))
    else:
        add("cubicBezTo", (x2 / 2, 0), (x2, h / 4), (x2, h / 2))
        add("cubicBezTo", (x2, h * 3 / 4), ((w + x2) / 2, h), (w, h))
    path_list.append(path)
    geometry.append(path_list)
    return geometry


# ---------------------------------------------------------------- conversion


@dataclass
class ImportResult:
    deck: str
    files: dict[str, bytes]
    report: dict[str, object]


class Converter:
    def __init__(self, package: Package, deck_name: str, figures: str = "figures", include_notes: bool = True,
                 scratch: Path | None = None):
        self.package = package
        self.scratch = scratch
        self.converted: dict[str, str] = {}
        self.posters: dict[str, str] = {}
        self.missing_tools: dict[str, list[str]] = {}
        self.deck_name = deck_name
        self.figures = figures
        self.include_notes = include_notes
        self.files: dict[str, bytes] = {}
        self.media_names: dict[str, str] = {}
        self.media_hashes: dict[str, str] = {}
        self.unsupported_media: dict[str, str] = {}
        presentation = package.xml("ppt/presentation.xml")
        self.presentation = presentation
        size = presentation.find(P + "sldSz")
        self.width = number(size.get("cx") if size is not None else None, 12192000)
        self.height = number(size.get("cy") if size is not None else None, 6858000)
        self.default_style = presentation.find(P + "defaultTextStyle")
        self.reports: list[SlideReport] = []
        self.text_color = Color((0, 0, 0))

    # Geometry helpers ----------------------------------------------------

    def pct_x(self, value: float) -> str:
        return _format(value / self.width * 100)

    def pct_y(self, value: float) -> str:
        return _format(value / self.height * 100)

    def px(self, value: float, axis: str) -> float:
        return value / (self.width if axis == "x" else self.height) * (SLIDE_WIDTH_PX if axis == "x" else SLIDE_HEIGHT_PX)

    # Media ---------------------------------------------------------------

    def media(self, part: str) -> str:
        """Copy a package part into the figures folder once and return its project path."""
        if part in self.media_names:
            return self.media_names[part]
        data = self.package.read(part)
        digest = hashlib.sha256(data).hexdigest()
        if digest in self.media_hashes:
            path = self.media_hashes[digest]
        else:
            base = posixpath.basename(part)
            stem, dot, suffix = base.rpartition(".")
            if not dot:
                stem, suffix = base, "bin"
            suffix = re.sub(r"[^A-Za-z0-9]", "", suffix.split("&")[0].split("?")[0]).lower()[:8] or "bin"
            stem = re.sub(r"[^A-Za-z0-9_-]+", "-", stem).strip("-") or "media"
            # PowerPoint keeps pictures under names such as .bin or .jfif: trust the bytes.
            kind = conversion.sniff(data)
            if kind and suffix not in SAME_FORMAT.get(kind, {kind}):
                suffix = kind
            path = self._store(stem, suffix, data)
            self.media_hashes[digest] = path
        self.media_names[part] = path
        return path

    def _free(self, stem: str, suffix: str) -> str:
        path = f"{self.figures}/{stem}.{suffix}"
        counter = 2
        while path in self.files:
            path = f"{self.figures}/{stem}-{counter}.{suffix}"
            counter += 1
        return path

    def _store(self, stem: str, suffix: str, data: bytes) -> str:
        """Write a media file, converted for browsers when a tool on PATH can."""
        kind = {"tif": "tiff", "jpeg": "jpg"}.get(suffix, suffix)
        tool = conversion.tool_for(kind)
        name = MEDIA_NAMES.get(kind, f".{suffix} file")
        if tool is None or self.scratch is None:
            path = self._free(stem, suffix)
            self.files[path] = data
            return path
        work = Path(self.scratch) / f"{len(self.files):04d}"
        work.mkdir(parents=True)
        source = work / f"source.{suffix}"
        source.write_bytes(data)
        try:
            if kind in conversion.VIDEOS_FOR_FFMPEG:
                video, poster = conversion.convert_video(source, work, "converted")
                path = self._free(stem, video.suffix.lstrip("."))
                self.files[path] = video.read_bytes()
                poster_path = self._free(f"{stem}-poster", "jpg")
                self.files[poster_path] = poster.read_bytes()
                self.posters[path] = poster_path
            else:
                image = conversion.convert_image(source, kind, work, "converted")
                path = self._free(stem, image.suffix.lstrip("."))
                self.files[path] = image.read_bytes()
            note = f"{name} converted for browsers with {'Inkscape' if tool == 'inkscape' else 'FFmpeg'}"
            if tool == "inkscape":
                note += "; metafile renderers differ, so compare it with PowerPoint"
            self.converted[path] = note
            return path
        except conversion.MissingTool as error:
            path = self._free(stem, suffix)
            self.files[path] = data
            self.missing_tools.setdefault(error.tool, []).append(path)
            return path
        except conversion.ConversionFailed as error:
            path = self._free(stem, suffix)
            self.files[path] = data
            self.unsupported_media[path] = f"{name}: conversion failed ({error}); convert it by hand"
            return path
        finally:
            for leftover in work.iterdir():
                leftover.unlink()
            work.rmdir()

    def cropped(self, part: str, path: str, crop: tuple[float, float, float, float] | None,
                item: Item | None = None) -> str:
        """An SVG that shows a picture exactly as PowerPoint frames it, stretched to its box.

        It reproduces the crop window, mirroring, and an elliptical or rounded
        clip. The picture is embedded because an SVG used as an image may not
        load other files.
        """
        import base64

        left, top, right, bottom = crop or (0.0, 0.0, 0.0, 0.0)
        width, height = 1 - left - right, 1 - top - bottom
        content = '<image href="{href}" x="0" y="0" width="1" height="1" preserveAspectRatio="none"/>'
        clip = ""
        if item is not None:
            if item.flip_h or item.flip_v:
                cx, cy = left + width / 2, top + height / 2
                sx, sy = (-1 if item.flip_h else 1), (-1 if item.flip_v else 1)
                content = (f'<g transform="translate({_format_precise(cx * (1 - sx))} {_format_precise(cy * (1 - sy))}) '
                           f'scale({sx} {sy})">' + content + "</g>")
            box_w, box_h = max(self.px(item.w, "x"), 0.01), max(self.px(item.h, "y"), 0.01)
            if item.geometry in ("ellipse", "roundRect"):
                if item.geometry == "ellipse":
                    shape = (f'<ellipse cx="{_format_precise(left + width / 2)}" cy="{_format_precise(top + height / 2)}" '
                             f'rx="{_format_precise(width / 2)}" ry="{_format_precise(height / 2)}"/>')
                else:
                    radius = min(box_w, box_h) * item.adjust.get("adj", 16667) / 100000
                    shape = (f'<rect x="{_format_precise(left)}" y="{_format_precise(top)}" width="{_format_precise(width)}" '
                             f'height="{_format_precise(height)}" rx="{_format_precise(radius * width / box_w)}" '
                             f'ry="{_format_precise(radius * height / box_h)}"/>')
                clip = f'<clipPath id="frame">{shape}</clipPath>'
                content = '<g clip-path="url(#frame)">' + content + "</g>"

        suffix = path.rsplit(".", 1)[-1].lower()
        mime = {"jpg": "image/jpeg", "jpeg": "image/jpeg", "svg": "image/svg+xml"}.get(suffix, f"image/{suffix}")
        data = base64.b64encode(self.package.read(part)).decode("ascii")
        svg = (
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="{_format_precise(left)} {_format_precise(top)} '
            f'{_format_precise(width)} {_format_precise(height)}" preserveAspectRatio="none">'
            + clip + content.replace("{href}", f"data:{mime};base64,{data}") + "</svg>\n"
        ).encode("ascii")
        digest = hashlib.sha256(svg).hexdigest()
        if digest in self.media_hashes:
            return self.media_hashes[digest]
        stem = path.rsplit("/", 1)[-1].rsplit(".", 1)[0]
        result, counter = f"{self.figures}/{stem}-framed.svg", 2
        while result in self.files:
            result = f"{self.figures}/{stem}-framed-{counter}.svg"
            counter += 1
        self.files[result] = svg
        self.media_hashes[digest] = result
        return result

    # Slides ---------------------------------------------------------------

    def slide_parts(self) -> list[tuple[str, str]]:
        parts = []
        listing = self.presentation.find(P + "sldIdLst")
        for entry in listing.findall(P + "sldId") if listing is not None else []:
            relationship = self.package.target("ppt/presentation.xml", entry.get(R + "id"))
            if relationship is not None and self.package.has(relationship.target):
                parts.append((entry.get("id", ""), relationship.target))
        return parts

    def sections(self) -> dict[str, str]:
        """Map the first slide id of each PowerPoint section to its name."""
        starts: dict[str, str] = {}
        for section in self.presentation.iter("{http://schemas.microsoft.com/office/powerpoint/2010/main}section"):
            ids = [entry.get("id", "") for entry in section.iter(P14 + "sldId")]
            if ids:
                starts[ids[0]] = section.get("name", "Section")
        return starts

    def context(self, part: str) -> tuple[Context, Element]:
        root = self.package.xml(part)
        layout = next((rel.target for rel in self.package.related(part, "slideLayout")), None)
        master = next((rel.target for rel in self.package.related(layout, "slideMaster")), None) if layout else None
        theme_part = next((rel.target for rel in self.package.related(master, "theme")), None) if master else None
        theme = Theme(self.package.xml(theme_part) if theme_part and self.package.has(theme_part) else None)
        master_root = self.package.xml(master) if master else None
        colors = color_map(master_root.find(P + "clrMap") if master_root is not None else None)
        for source in ([self.package.xml(layout)] if layout else []) + [root]:
            override = source.find(f"{P}clrMapOvr/{A}overrideClrMapping")
            if override is not None:
                colors = color_map(override, colors)
        context = Context(self.package, part, layout, master, theme, colors, self.default_style)
        context.package_width = self.width  # type: ignore[attr-defined]
        context.package_height = self.height  # type: ignore[attr-defined]
        return context, root

    def background(self, context: Context, root: Element) -> tuple[Color | None, str | None, str]:
        """The slide's background color or picture, and the part that defines it."""
        sources = [(root, context.part, "slide")]
        if context.layout_root is not None:
            sources.append((context.layout_root, context.layout, "layout"))
        if context.master_root is not None:
            sources.append((context.master_root, context.master, "master"))
        for element, part, origin in sources:
            background = element.find(f"{P}cSld/{P}bg")
            if background is None:
                continue
            properties = background.find(P + "bgPr")
            if properties is not None:
                fill = _fill_element(properties)
                if fill is None:
                    continue
                name = fill.tag.split("}")[-1]
                if name == "blipFill":
                    item = Item("bg", "background", "picture", 0, 0, self.width, self.height)
                    reader = SlideReader(context, SlideReport(0, 0))
                    reader._blip(fill, item, part or context.part)
                    if item.image:
                        return None, item.image, origin
                    continue
                if name == "gradFill":
                    stop = fill.find(f"{A}gsLst/{A}gs")
                    return (context.color(stop) if stop is not None else None), None, origin
                if name == "noFill":
                    return Color((1, 1, 1)), None, origin
                return context.color(fill), None, origin
            reference = background.find(P + "bgRef")
            if reference is not None:
                return context.color(reference), None, origin
        return Color((1, 1, 1)), None, "default"

    def notes(self, part: str) -> str:
        relationship = next(iter(self.package.related(part, "notesSlide")), None)
        if relationship is None or not self.package.has(relationship.target):
            return ""
        root = self.package.xml(relationship.target)
        context, _ = self.context(part)
        context.part = relationship.target
        for shape in root.iter(P + "sp"):
            ph = shape.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
            body = shape.find(P + "txBody")
            if ph is not None and ph.get("type") == "body" and body is not None:
                text = TextReader(context, None, []).read(body)
                return markdown(text, hard_break="\\\n").strip()
        return ""

    def convert(self, source_name: str) -> ImportResult:
        section_starts = self.sections()
        section_ids: set[str] = set()
        footers: list[str | None] = []
        slide_parts = self.slide_parts()
        if not slide_parts:
            raise PackageError("The presentation has no slides")
        dark_slides = 0
        for _, part in slide_parts:
            context, root = self.context(part)
            color, _, _ = self.background(context, root)
            dark_slides += color is not None and color.luminance < 0.25
        dark = dark_slides * 2 > len(slide_parts)
        deck_theme = "scientific-dark" if dark else "scientific-light"
        theme_background = Color((0.09, 0.125, 0.165)) if dark else Color((0.984, 0.988, 0.992))
        rendered: list[dict[str, object]] = []
        for number_, (slide_id, part) in enumerate(slide_parts, start=1):
            rendered.append(self.slide(number_, part, slide_id in section_starts and section_starts[slide_id], theme_background,
                                       deck_theme))
            footers.append(rendered[-1]["footer"])  # type: ignore[arg-type]
        shared_footer = None
        visible_footers = [footer for footer, item in zip(footers, rendered) if not item["hidden"]]
        if visible_footers and all(f == visible_footers[0] for f in visible_footers) and visible_footers[0]:
            shared_footer = visible_footers[0]
        if not any(footers):
            shared_footer = None

        active = [item for item in rendered if not item["hidden"]]
        if not active:
            for item in rendered:
                item["hidden"] = False
                item["report"].hidden = False  # type: ignore[union-attr]
                item["report"].warn("Every slide was hidden in PowerPoint; this one is kept visible")  # type: ignore[union-attr]
        # The deck's title alignment is the one most content-slide titles use.
        alignments = [item["title_align"] for item in rendered if item["title_align"] and not item["front"]]
        alignments = alignments or [item["title_align"] for item in rendered if item["title_align"]]
        title_align = max(("left", "center", "right"), key=alignments.count) if alignments else "left"
        if alignments.count("left") == alignments.count(title_align):
            title_align = "left"
        chunks: list[str] = []
        trash: list[str] = []
        for item in rendered:
            text = self.finish_slide(item, shared_footer, title_align)
            if item["hidden"]:
                trash.append(text)
                continue
            if item["section"]:
                chunks.append(_section_heading(str(item["section"]), section_ids))
            chunks.append(text)
        if trash:
            chunks.append("# Trash {#quarkfoil-trash .section .trash}")
            chunks.extend(trash)

        core = self.package.xml("docProps/core.xml") if self.package.has("docProps/core.xml") else None
        title = ""
        author = ""
        if core is not None:
            title = (core.findtext(DC + "title") or "").strip()
            author = (core.findtext(DC + "creator") or "").strip()
        if not title:
            first = next((item for item in rendered if item["title"]), None)
            title = str(first["title"]) if first else source_name.rsplit(".", 1)[0]
        metadata: dict[str, object] = {"title": title}
        if author:
            metadata["author"] = author
        ratio = self.width / self.height
        metadata["aspect-ratio"] = "16:9" if abs(ratio - 16 / 9) < 0.02 else ("4:3" if abs(ratio - 4 / 3) < 0.02 else f"{self.width:.0f}:{self.height:.0f}")
        metadata["theme"] = deck_theme
        metadata["assets"] = {"figures": self.figures}
        defaults: dict[str, str] = {}
        if shared_footer:
            defaults["footer"] = shared_footer
        if title_align != "left":
            defaults["title-align"] = title_align
        if defaults:
            metadata["defaults"] = defaults
        front = yaml.safe_dump(metadata, sort_keys=False, allow_unicode=True, width=1000).strip()
        deck = "---\n" + front + "\n---\n\n" + "\n\n---\n\n".join(chunks) + "\n"
        self.files[self.deck_name] = deck.encode("utf-8")
        report = self.report(source_name, ratio, deck_theme)
        return ImportResult(self.deck_name, self.files, report)

    def report(self, source_name: str, ratio: float, deck_theme: str) -> dict[str, object]:
        counts: dict[str, int] = {}
        for slide in self.reports:
            for entry in slide.objects:
                counts[entry.fidelity] = counts.get(entry.fidelity, 0) + 1
        warnings = []
        if abs(ratio - 16 / 9) >= 0.02:
            warnings.append(
                f"The PowerPoint slides are {ratio:.3f}:1, but Quarkfoil renders 16:9. Positions are kept as "
                "percentages, so objects are stretched horizontally; review every slide."
            )
        for tool, paths in sorted(self.missing_tools.items()):
            count = len(paths)
            warnings.append(
                f"{count} file{'s' if count != 1 else ''} need{'s' if count == 1 else ''} {tool}, which is not installed, "
                f"to work in browsers ({', '.join(paths[:3])}{', ...' if count > 3 else ''}). Install "
                f"{conversion.INSTALL_HINTS[tool]}, then import again with --force."
            )
        for path, reason in sorted(self.unsupported_media.items()):
            if not any(path in paths for paths in self.missing_tools.values()):
                warnings.append(f"{path}: {reason}")
        return {
            "format": "quarkfoil-import-report",
            "version": 1,
            "source": source_name,
            "deck": self.deck_name,
            "theme": deck_theme,
            "summary": {"slides": len(self.reports), "objects": counts},
            "fidelity": {
                "exact": "Reproduced from the PowerPoint data; still check the rendered page for fit.",
                "approximate": "Represented with a nearby Quarkfoil feature; the notes say what differs.",
                "review": "Present but likely wrong: unsupported format, mixed styling, or unrecognised content.",
                "dropped": "Not in the deck; the notes say what was there.",
            },
            "warnings": warnings,
            "slides": [slide.as_dict() for slide in self.reports],
        }

    # One slide --------------------------------------------------------------

    def slide(self, number_: int, part: str, section: str | bool, theme_background: Color, deck_theme: str) -> dict[str, object]:
        context, root = self.context(part)
        hidden = root.get("show") in ("0", "false")
        report = SlideReport(number_, number_, hidden=hidden)
        self.reports.append(report)
        reader = SlideReader(context, report)
        show_master = root.get("showMasterSp") not in ("0", "false")
        layout_shows_master = context.layout_root is None or context.layout_root.get("showMasterSp") not in ("0", "false")
        if show_master:
            if layout_shows_master and context.master_root is not None:
                tree = context.master_root.find(f"{P}cSld/{P}spTree")
                if tree is not None:
                    reader.read_tree(tree, "master", part=context.master)
            if context.layout_root is not None:
                tree = context.layout_root.find(f"{P}cSld/{P}spTree")
                if tree is not None:
                    reader.read_tree(tree, "layout", part=context.layout)
        tree = root.find(f"{P}cSld/{P}spTree")
        if tree is not None:
            reader.read_tree(tree, "slide")
        shape_fragments, paragraph_fragments, animation_notes = animations(root)
        for note in animation_notes:
            report.warn(note)

        self.text_color = context.text_color
        background, background_image, background_origin = self.background(context, root)
        attributes: list[str] = []
        title_item = next((item for item in reader.items if item.placeholder_type in TITLE_TYPES
                           and item.text is not None and not item.text.empty), None)
        subtitle_item = next((item for item in reader.items if item.placeholder_type == "subTitle"
                              and item.text is not None and not item.text.empty), None)
        footer_item = next((item for item in reader.items if item.placeholder_type == "ftr"
                            and item.text is not None and not item.text.empty), None)
        layout_type = context.layout_root.get("type") if context.layout_root is not None else None
        title = _title_text(title_item.text) if title_item else ""
        report.title = title or f"Slide {number_}"
        content: list[Item] = []
        for item in reader.items:
            if item in (title_item, subtitle_item, footer_item):
                continue
            if item.placeholder_type in CHROME_TYPES:
                continue
            if item.placeholder_type == "ftr":
                continue
            if item.kind in ("text", "shape") and item.text is not None and item.text.empty and item.fill is None and item.line is None:
                continue
            if item.kind == "text" and (item.text is None or item.text.empty):
                continue
            content.append(item)

        if background is not None and background.distance(theme_background) > 0.06:
            attributes.append(f'background="{background.hex(False)}"')
            if (background.luminance < 0.25) != (deck_theme == "scientific-dark"):
                attributes.append(f'theme="{"scientific-dark" if background.luminance < 0.25 else "scientific-light"}"')
        layout, reason, cells = self.choose_layout(title_item, subtitle_item, content, layout_type, shape_fragments)
        report.layout, report.reason = layout, reason
        title_overlay = layout == "free" and title_item is not None
        if title_overlay:
            # Keep the title in PowerPoint's stacking order among the overlays.
            content = [item for item in reader.items if item is title_item or item in content]
        if layout in ("1-1",) and cells:
            split = cells[0][2]
            attributes.append(f'columns="{split[0]} {split[1]}"')
        heading_level = "#" if layout == "front" else "##"
        heading_text = title or f"Slide {number_}"
        if layout != "free" and not title:
            heading_text = "---"
        if layout == "free":
            heading_text = title or f"Slide {number_}"
        classes = [f".layout-{layout}"]
        if hidden:
            classes.append(".trashed")
        heading = f"{heading_level} {_escape_heading(heading_text)} {{{' '.join(classes + attributes)}}}"
        if title_item and not title_overlay:
            report.add("title", title_item, "title", "exact")
        lines = [heading]
        if layout == "front" and subtitle_item is not None and subtitle_item.text is not None:
            lines.append("")
            lines.append("## " + _escape_heading(_title_text(subtitle_item.text)))
            report.add("subtitle", subtitle_item, "subtitle", "exact")
        used: set[str] = set()
        identifiers: set[str] = {"title", "subtitle"}
        for cell_name, item, _ in cells:
            used.add(id(item))  # type: ignore[arg-type]
            lines.append("")
            lines.extend(self.cell(cell_name, item, report, shape_fragments, paragraph_fragments, identifiers))
        z = 1
        if background_image:
            path = self.media(background_image)
            self.check_media(background_image, path)
            identifier = _unique("background", identifiers)
            lines.append("")
            lines.append(f'::: overlay {{#{identifier} type="image" x="0" y="0" w="100" h="100" z="{z}" locked="true"}}')
            lines.append(f"![]({path}){{fit=cover}}")
            lines.append(":::")
            z += 1
            report.objects.append(ObjectReport(identifier, f"background picture (from the slide {background_origin})",
                                               "image", "exact" if self.media_ok(path) else "review"))
        for item in content:
            if id(item) in used:  # type: ignore[comparison-overlap]
                continue
            fragment = _fragment_for(item, shape_fragments)
            produced = self.overlay(item, z, fragment, report, paragraph_fragments, identifiers, layout)
            if produced:
                lines.append("")
                lines.extend(produced)
                z += 1
        footer = None
        if footer_item is not None and footer_item.text is not None:
            footer = markdown(footer_item.text, hard_break=" ").replace("\n", " ").strip() or None
        notes = self.notes(part) if self.include_notes else ""
        return {
            "title_align": _title_alignment(title_item) if title_item is not None and not title_overlay else None,
            "front": layout == "front",
            "lines": lines, "hidden": hidden, "section": section, "footer": footer, "title": title,
            "notes": notes, "report": report,
        }

    def finish_slide(self, item: dict[str, object], shared_footer: str | None, title_align: str = "left") -> str:
        lines = list(item["lines"])  # type: ignore[arg-type]
        align = item.get("title_align")
        if align and align != title_align:
            lines[0] = lines[0][:-1] + f' title-align="{align}"}}'
        footer = item["footer"]
        if shared_footer and not footer:
            lines[0] = lines[0][:-1] + ' footer="none"}'
        elif footer and footer != shared_footer:
            lines += ["", "::: footer", str(footer), ":::"]
        if item["notes"]:
            lines += ["", "::: notes", str(item["notes"]), ":::"]
        return "\n".join(lines)

    # Layout choice -----------------------------------------------------------

    def title_fits(self, title: Item, content: list[Item]) -> str | None:
        """Why a Quarkfoil slide title would not stand in for the PowerPoint one, if it would not."""
        x, y = title.x / self.width * 100, title.y / self.height * 100
        w, h = title.w / self.width * 100, title.h / self.height * 100
        alignment = _title_alignment(title)
        # Where the aligned text sits in PowerPoint: its left edge, center, or right edge.
        anchor = {"left": x, "center": x + w / 2, "right": x + w}[alignment]
        expected = {"left": 4.5, "center": 50.0, "right": 95.5}[alignment]
        if y + h / 2 > 20 or not (w > 60 or abs(anchor - expected) < 20):
            return f"the PowerPoint title is not at the top {alignment}, where Quarkfoil would draw it"
        characters = len(title.text.plain()) if title.text else 0
        width = min(91.0, characters * 1.8 + 2)
        left_edge = {"left": 4.5, "center": 50 - width / 2, "right": 95.5 - width}[alignment]
        extent = (left_edge, 5.7, left_edge + width, 15.6)  # Rendered title text, in percent.
        for item in content:
            covering = item.kind in ("picture", "video", "custom", "table") or (
                item.kind == "shape" and item.fill is not None and item.fill.alpha > 0.05
            )
            if not covering:
                continue
            left, top = item.x / self.width * 100, item.y / self.height * 100
            right, bottom = left + item.w / self.width * 100, top + item.h / self.height * 100
            if left < extent[2] and right > extent[0] and top < extent[3] and bottom > extent[1]:
                return "a picture or filled shape would cover the title, which Quarkfoil draws beneath overlays"
        return None

    def choose_layout(self, title: Item | None, subtitle: Item | None, content: list[Item],
                      layout_type: str | None, fragments: dict[str, int]) -> tuple[str, str, list[tuple[str, Item, tuple[int, int]]]]:
        if layout_type == "title" or (title is not None and title.placeholder_type == "ctrTitle") or subtitle is not None:
            return "front", "PowerPoint title-slide layout", []
        if title is not None:
            problem = self.title_fits(title, content)
            if problem:
                return "free", problem + "; the title is a positioned overlay", []
        if title is None:
            if not content:
                return "free", "no title and no content", []
            return "free", "no title: every object is positioned on the full slide", []
        primary = [item for item in content if item.origin == "slide"]
        candidates = [item for item in primary if _cell_candidate(item) and _fragment_for(item, fragments) is None]
        if len(primary) == 1 and len(candidates) == 1 and candidates[0].kind == "text":
            return "1", "title and one text region", [("core", candidates[0], (0, 0))]
        if len(primary) == 2 and len(candidates) == 2:
            left, right = sorted(candidates, key=lambda item: item.x)
            if left.x + left.w <= right.x + 0.02 * self.width and any(item.kind == "text" for item in candidates):
                split = ((left.x + left.w) + right.x) / 2 / self.width * 100
                left_share = max(10, min(90, round(split - 4.5)))
                right_share = max(10, min(90, round(95.5 - split)))
                return "1-1", "title and two side-by-side regions", [
                    ("left", left, (left_share, right_share)), ("right", right, (left_share, right_share)),
                ]
        if not primary:
            return "1", "title only", []
        return "0", "positioned objects kept at their PowerPoint coordinates", []

    # Emission -------------------------------------------------------------------

    def media_ok(self, path: str) -> bool:
        return path.rsplit(".", 1)[-1].lower() in BROWSER_IMAGES | BROWSER_VIDEOS

    def check_media(self, part: str, path: str) -> list[str]:
        if path in self.converted:
            return [self.converted[path]]
        suffix = path.rsplit(".", 1)[-1].lower()
        if suffix in BROWSER_IMAGES | BROWSER_VIDEOS:
            return []
        if path in self.unsupported_media:
            return [self.unsupported_media[path]]
        kind = MEDIA_NAMES.get(suffix, f".{suffix} file")
        tool = conversion.tool_for({"tif": "tiff"}.get(suffix, suffix))
        verb = "play" if suffix in conversion.VIDEOS_FOR_FFMPEG else "display"
        if tool:
            label = "FFmpeg" if tool == "ffmpeg" else "Inkscape"
            reason = f"{kind}: browsers cannot {verb} it; install {label} and import again with --force to convert it"
        else:
            reason = f"{kind}: browsers cannot {verb} it, and Quarkfoil has no converter for it; convert it by hand"
        self.unsupported_media[path] = reason
        return [reason]

    def cell(self, name: str, item: Item, report: SlideReport, shape_fragments: dict[str, int],
             paragraph_fragments: dict[tuple[str, int], int], identifiers: set[str]) -> list[str]:
        identifiers.add(name)
        if item.kind == "picture" and item.image:
            path = self.media(item.image)
            notes = self.check_media(item.image, path)
            if item.crop:
                notes.append("PowerPoint crop not reproduced; the whole picture is shown")
            report.add(name, item, "image cell", "review" if notes and not self.media_ok(path) else "exact", notes)
            return [f"::: {name}", f"![{_alt(item.description)}]({path}){{fit=contain}}", ":::"]
        text = item.text or TextBody([])
        size = dominant_size(text)
        attributes = f' {{font-size="{_em(size, CELL_POINTS_PER_EM)}"}}' if size else ""
        fragments = {index: value for (spid, index), value in paragraph_fragments.items() if spid == item.sid}
        notes = self.text_notes(text, item)
        report.add(name, item, "text cell", "exact", notes)
        return [f"::: {name}{attributes}", markdown(text, hard_break="\\\n", fragments=fragments), ":::"]

    def text_notes(self, text: TextBody, item: Item) -> list[str]:
        notes = []
        sizes = {round(run.size) for run in text.runs if run.kind == "text" and run.text.strip()}
        if sizes and max(sizes) > 1.3 * min(sizes):
            notes.append(f"mixed text sizes {min(sizes)}-{max(sizes)} pt reduced to one size")
        colors = {run.color.hex(False) for run in text.runs if run.color is not None}
        if len(colors) > 1:
            notes.append("mixed text colors reduced to one color")
        if text.vertical not in ("horz", None):
            notes.append(f"vertical text ({text.vertical}) imported horizontally")
        return notes

    def overlay(self, item: Item, z: int, fragment: int | None, report: SlideReport,
                paragraph_fragments: dict[tuple[str, int], int], identifiers: set[str], layout: str) -> list[str]:
        common = {"z": str(z)}
        if fragment is not None:
            common["fragment"] = str(fragment)
        if item.rotation and abs(item.rotation) > 0.01 and item.kind != "line":
            common["rotation"] = _format(item.rotation if item.rotation <= 180 else item.rotation - 360)
        if item.origin != "slide":
            common["locked"] = "true"

        def box(x: float, y: float, w: float, h: float) -> dict[str, str]:
            return {"x": self.pct_x(x), "y": self.pct_y(y), "w": self.pct_x(max(w, 0)), "h": self.pct_y(max(h, 0))}

        prefix = "template-" if item.origin != "slide" else ""
        kind = item.kind
        if kind in ("audio", "graphic"):
            notes = ["audio is not supported"] if kind == "audio" else []
            report.add(f"{prefix}{kind}-{item.sid}", item, kind, "dropped", notes + [
                f"was at x={self.pct_x(item.x)}% y={self.pct_y(item.y)}% w={self.pct_x(item.w)}% h={self.pct_y(item.h)}%"
            ])
            return []
        if kind == "video":
            identifier = _unique(f"{prefix}video-{item.sid}", identifiers)
            attributes = {"type": "video"}
            notes: list[str] = []
            if item.video:
                attributes["src"] = self.media(item.video)
                notes += self.check_media(item.video, attributes["src"])
            elif item.image_external:
                report.add(identifier, item, "video", "dropped", [f"linked video not imported: {item.image_external}"])
                return []
            if item.image:
                attributes["poster"] = self.media(item.image)
                notes += [note for note in self.check_media(item.image, attributes["poster"]) if note not in notes]
            elif attributes.get("src") in self.posters:
                attributes["poster"] = self.posters[attributes["src"]]
            attributes.update(box(item.x, item.y, item.w, item.h))
            attributes["controls"] = "true"
            attributes.update(common)
            playable = "src" in attributes and self.media_ok(attributes["src"])
            report.add(identifier, item, "video", "exact" if playable else "review", notes)
            return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", ":::"]
        if kind == "ink":
            return self.ink(item, prefix, common, report, identifiers)
        if kind == "picture" and item.latex is not None:
            return self.latex_overlay(item, prefix, common, report, identifiers)
        if kind == "picture":
            identifier = _unique(f"{prefix}image-{item.sid}", identifiers)
            if not item.image:
                note = f"linked picture not imported: {item.image_external}" if item.image_external else "picture data missing"
                report.add(identifier, item, "image", "dropped", [note])
                return []
            path = self.media(item.image)
            notes = self.check_media(item.image, path)
            fit = "fit=stretch"
            mirrored = item.flip_h or item.flip_v
            clipped = item.geometry in ("ellipse", "roundRect")
            one_axis = item.crop is not None and min(item.crop) >= 0 and (
                abs(item.crop[0]) + abs(item.crop[2]) < 0.001 or abs(item.crop[1]) + abs(item.crop[3]) < 0.001
            )
            if (mirrored or clipped or (item.crop and not one_axis)) and self.media_ok(path):
                original = path
                path = self.cropped(item.image, path, item.crop, item)
                done = [label for label, flag in (("crop", item.crop), ("mirroring", mirrored),
                                                   (f"{item.geometry} clip", clipped)) if flag]
                notes.append(f"PowerPoint {' and '.join(done)} reproduced by the SVG {path}, which embeds {original}")
            else:
                if item.crop and one_axis:
                    fit = _crop_fit(item.crop)
                    notes.append("PowerPoint crop reproduced with fit=cover and focus")
                elif item.crop:
                    notes.append("PowerPoint crop not reproduced; the whole picture is shown")
                if mirrored:
                    notes.append("mirrored picture shown unmirrored")
                if clipped:
                    notes.append(f"picture clipped to a {item.geometry} shape shown as a rectangle")
            if item.opacity < 0.999:
                fit += f' opacity="{_format(item.opacity)}"'
            if item.geometry and item.geometry not in ("rect", "custom", "ellipse", "roundRect"):
                notes.append(f"picture clipped to a {item.geometry} shape shown as a rectangle")
            attributes = {"type": "image", **box(item.x, item.y, item.w, item.h), **common}
            fidelity = "review" if item.review or not self.media_ok(path) else "exact"
            report.add(identifier, item, "image", fidelity, notes)
            return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", f"![{_alt(item.description)}]({path}){{{fit}}}", ":::"]
        if kind == "table":
            identifier = _unique(f"{prefix}table-{item.sid}", identifiers)
            rows = item.table or []
            size = next((dominant_size(cell) for row in rows for cell in row if dominant_size(cell)), None)
            markdown_rows = []
            for row in rows:
                cells = [markdown(cell, hard_break=" ").replace("\n\n", " ").replace("\n", " ").replace("|", r"\|") or " " for cell in row]
                markdown_rows.append("| " + " | ".join(cells) + " |")
            if not markdown_rows:
                return []
            width = max(len(row) for row in rows)
            markdown_rows.insert(1, "|" + "---|" * width)
            attributes = {"type": "markdown", **box(item.x, item.y, item.w, item.h), **common}
            if size:
                attributes["font-size"] = _em(size * 0.68 / 0.72, PROSE_POINTS_PER_EM)
            report.add(identifier, item, "table", "approximate", ["table styling replaced by the theme's table style"])
            return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", "\n".join(markdown_rows), ":::"]
        if kind == "line":
            return self.line(item, prefix, common, report, identifiers)
        if kind == "custom":
            return self.custom(item, prefix, common, report, identifiers)

        text = item.text
        has_text = text is not None and not text.empty
        fragments = {index: value for (spid, index), value in paragraph_fragments.items() if spid == item.sid}
        visible_shape = item.fill is not None or item.line is not None
        shape = SHAPE_MAP.get(item.geometry or "rect")
        if kind == "shape" and visible_shape and item.geometry in POLYGON_PRESETS:
            points = _polygon(item)
            if points:
                item.custom = _polygon_geometry(item, points)
                return self.custom(item, prefix, common, report, identifiers, kind=f"PowerPoint shape '{item.geometry}'")
        if kind == "shape" and visible_shape and item.geometry in CURVED_ARROWS:
            identifier = _unique(f"{prefix}shape-{item.sid}", identifiers)
            (bx, by, bw, bh), start, end, heads, share = _curved_arrow(item)
            color = item.fill or item.line
            thickness_px = min(self.px(item.w, "x"), self.px(item.h, "y")) * share
            attributes = {
                "type": "shape", "shape": "arc", **box(bx, by, bw, bh), "stroke": color.hex() if color else "#000000",
                "stroke-width": _format(max(1.0, thickness_px)), "start-angle": _format(start),
                "end-angle": _format(end), "heads": heads, **common,
            }
            report.add(identifier, item, "shape", "approximate", [
                f"PowerPoint shape '{item.geometry}' drawn as a native arc" + (" with an arrowhead" if heads != "none" else "")
                + "; check its direction"
            ])
            return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", ":::"]
        if kind == "shape" and visible_shape and shape is None:
            identifier = f"{prefix}shape-{item.sid}"
            report.add(identifier, item, "shape", "dropped", [
                f"PowerPoint shape '{item.geometry}' has no Quarkfoil equivalent; it was at "
                f"x={self.pct_x(item.x)}% y={self.pct_y(item.y)}% w={self.pct_x(item.w)}% h={self.pct_y(item.h)}%"
                + (f" with text {text.plain()!r}" if has_text and text is not None else "")
            ])
            if not has_text:
                return []
            visible_shape = False
        if kind == "shape" and visible_shape and shape is not None:
            identifier = _unique(f"{prefix}shape-{item.sid}", identifiers)
            if shape == "ellipse" and abs(self.px(item.w, "x") - self.px(item.h, "y")) < 1.5:
                shape = "circle"
            attributes = {"type": "shape", "shape": shape, **box(item.x, item.y, item.w, item.h)}
            attributes["fill"] = item.fill.hex() if item.fill is not None else "#ffffff00"
            attributes["stroke"] = item.line.hex() if item.line is not None else "#00000000"
            attributes["stroke-width"] = _format(item.line_width)
            if item.dash != "solid":
                attributes["stroke-style"] = item.dash
            if item.shadow:
                attributes["shadow"] = "true"
            notes: list[str] = []
            if item.geometry in APPROXIMATE_SHAPES:
                notes.append(f"PowerPoint shape '{item.geometry}' drawn as '{shape}'")
            if item.gradient:
                notes.append("gradient fill drawn as its first color")
            if shape == "arc":
                start = item.adjust.get("adj1", 16200000) / 60000
                end = item.adjust.get("adj2", 0) / 60000
                if item.flip_h:
                    start, end = 180 - end, 180 - start
                if item.flip_v:
                    start, end = -end, -start
                attributes["start-angle"] = _format(start % 360)
                attributes["end-angle"] = _format(end % 360)
                head, tail = item.heads
                attributes["heads"] = "both" if head and tail else "start" if head else "end" if tail else "none"
                attributes.pop("fill", None)
            elif item.flip_h or item.flip_v:
                if shape in ("triangle", "callout", "left-brace", "right-brace") :
                    if item.flip_v and shape == "triangle":
                        common = {**common, "rotation": _format((item.rotation + 180) % 360)}
                    elif item.flip_h and shape in ("left-brace", "right-brace"):
                        attributes["shape"] = "right-brace" if shape == "left-brace" else "left-brace"
                    else:
                        notes.append("mirrored shape shown unmirrored")
            body = ""
            if has_text and text is not None:
                size = dominant_size(text)
                if size:
                    attributes["font-size"] = _em(size, PROSE_POINTS_PER_EM)
                color = dominant_color(text)
                if color is not None:
                    attributes["color"] = color.hex()
                alignment = dominant_alignment(text)
                if alignment != "center":
                    attributes["align"] = alignment
                body = markdown(text, hard_break="\n", fragments=fragments)
                notes += self.text_notes(text, item)
            attributes.update(common)
            report.add(identifier, item, "shape", "exact", notes)
            return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}"] + ([body] if body else []) + [":::"]
        if not has_text or text is None:
            return []
        # Text box or invisible shape with text.
        equation = text.only_math
        base = "title-text" if item.placeholder_type in TITLE_TYPES else f"{prefix}{'equation' if equation else 'text'}-{item.sid}"
        identifier = _unique(base, identifiers)
        left, top, right, bottom = text.insets
        alignment = dominant_alignment(text)
        x, y, w, h = item.x, item.y, item.w, item.h
        if alignment == "left":
            x, w = x + left, w - left
        elif alignment == "right":
            w = w - right
        y, h = y + top, h - top
        if not text.wrap:
            # PowerPoint never wraps this box, but Quarkfoil's font may be wider than
            # the original: give it room around its alignment point.
            slack = w * 0.15
            x -= {"left": 0, "center": slack / 2, "right": slack}[alignment]
            w += slack
        attributes = {"type": "equation" if equation else "markdown", **box(x, y, w, h)}
        size = dominant_size(text)
        notes = self.text_notes(text, item)
        if equation:
            lines = []
            for paragraph in text.paragraphs:
                for run in paragraph.visible_runs:
                    if run.text:
                        lines.append(run.text)
            latex = lines[0] if len(lines) == 1 else r"\begin{gathered}" + r" \\ ".join(lines) + r"\end{gathered}"
            if not any(run.display for run in text.runs):
                latex = r"\textstyle " + latex  # PowerPoint set this equation inline.
            body = "\\[\n" + latex + "\n\\]"
            if size:
                attributes["font-size"] = _em(size, EQUATION_POINTS_PER_EM)
        else:
            body = markdown(text, hard_break="\n", fragments=fragments)
            if size:
                attributes["font-size"] = _em(size, PROSE_POINTS_PER_EM)
        color = dominant_color(text)
        if color is not None and color.distance(self.text_color) > 0.08:
            attributes["color"] = color.hex()
        if alignment != "left":
            attributes["align"] = alignment
        if text.anchor in ("ctr", "b") and not equation and not text.autofit:
            notes.append(f"text anchored to the {'middle' if text.anchor == 'ctr' else 'bottom'} of its box; overlays anchor to the top")
        if item.fill is not None or item.line is not None:
            notes.append("box background or outline dropped")
        attributes.update(common)
        kind_name = "equation" if equation else "text"
        if equation and any("equation:" in note for note in item.notes):
            fidelity = "review"
        else:
            fidelity = "exact"
        report.add(identifier, item, kind_name, fidelity, notes)
        return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", body, ":::"]

    def ink(self, item: Item, prefix: str, common: dict[str, str], report: SlideReport, identifiers: set[str]) -> list[str]:
        identifier = _unique(f"{prefix}ink-{item.sid}", identifiers)
        if item.ink is None:
            report.add(identifier, item, "ink", "dropped", item.notes + [
                f"was at x={self.pct_x(item.x)}% y={self.pct_y(item.y)}% w={self.pct_x(item.w)}% h={self.pct_y(item.h)}%"
            ])
            return []
        data = item.ink.encode("utf-8")
        digest = hashlib.sha256(data).hexdigest()
        path = self.media_hashes.get(digest)
        if path is None:
            path = self._free(f"ink-s{len(self.reports):02d}-{item.sid}", "svg")
            self.files[path] = data
            self.media_hashes[digest] = path
        attributes = {"type": "image", "x": self.pct_x(item.x), "y": self.pct_y(item.y),
                      "w": self.pct_x(item.w), "h": self.pct_y(item.h), **common}
        report.add(identifier, item, "ink", "approximate", [
            f"handwritten ink drawn as the SVG {path}; pen pressure is averaged over each stroke"
        ])
        return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", f"![]({path}){{fit=stretch}}", ":::"]

    def latex_overlay(self, item: Item, prefix: str, common: dict[str, str], report: SlideReport,
                      identifiers: set[str]) -> list[str]:
        identifier = _unique(f"{prefix}equation-{item.sid}", identifiers)
        attributes = {"type": "equation", "x": self.pct_x(item.x), "y": self.pct_y(item.y),
                      "w": self.pct_x(item.w), "h": self.pct_y(item.h), "align": "center"}
        if item.latex_points:
            attributes["font-size"] = _em(item.latex_points, EQUATION_POINTS_PER_EM)
        attributes.update(common)
        notes = ["IguanaTeX equation rebuilt from its LaTeX source instead of its picture", *item.notes]
        report.add(identifier, item, "equation", "review" if item.review else "approximate", notes)
        return [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", "\\[\n" + item.latex + "\n\\]", ":::"]

    def line(self, item: Item, prefix: str, common: dict[str, str], report: SlideReport, identifiers: set[str]) -> list[str]:
        if item.geometry in CURVED_CONNECTORS:
            item.custom = _curved_connector(item)
            return self.custom(item, prefix, common, report, identifiers, kind="curved connector")
        cx, cy = item.x + item.w / 2, item.y + item.h / 2
        sx, sy = (-1 if item.flip_h else 1), (-1 if item.flip_v else 1)
        angle = math.radians(item.rotation)

        def place(u: float, v: float) -> tuple[float, float]:
            dx, dy = (u - item.w / 2) * sx, (v - item.h / 2) * sy
            return (cx + dx * math.cos(angle) - dy * math.sin(angle), cy + dx * math.sin(angle) + dy * math.cos(angle))

        if item.geometry == "bentConnector3":
            middle = item.w * item.adjust.get("adj1", 50000) / 100000
            points = [(0, 0), (middle, 0), (middle, item.h), (item.w, item.h)]
        elif item.geometry == "bentConnector2":
            points = [(0, 0), (item.w, 0), (item.w, item.h)]
        else:
            points = [(0, 0), (item.w, item.h)]
        notes = []
        if item.geometry in ("bentConnector4", "bentConnector5"):
            notes.append(f"{item.geometry} drawn as a straight arrow")
        placed = [place(u, v) for u, v in points]
        placed = [point for index, point in enumerate(placed) if index == 0 or point != placed[index - 1]]
        if len(placed) < 2:
            placed = [placed[0], placed[0]]
        lines: list[str] = []
        segments = list(zip(placed, placed[1:]))
        head, tail = item.heads
        base = f"{prefix}arrow-{item.sid}"
        for index, (start, end) in enumerate(segments):
            identifier = _unique(base if index == 0 else f"{base}-{index + 1}", identifiers)
            first, last = index == 0, index == len(segments) - 1
            start_head, end_head = head and first, tail and last
            heads = "both" if start_head and end_head else "start" if start_head else "end" if end_head else "none"
            attributes = {
                "type": "arrow", "x1": self.pct_x(start[0]), "y1": self.pct_y(start[1]),
                "x2": self.pct_x(end[0]), "y2": self.pct_y(end[1]), "heads": heads,
                "stroke": item.line.hex() if item.line is not None else "#00000000",
                "stroke-width": _format(item.line_width),
            }
            if item.dash != "solid":
                attributes["stroke-style"] = item.dash
            attributes.update({key: value for key, value in common.items() if key != "rotation"})
            if lines:
                lines.append("")
            lines += [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", ":::"]
            segment_notes = notes + (["one segment of an elbow connector"] if len(segments) > 1 else [])
            report.add(identifier, item, "arrow", "exact", segment_notes)
        return lines

    def custom(self, item: Item, prefix: str, common: dict[str, str], report: SlideReport, identifiers: set[str],
               kind: str = "custom shape") -> list[str]:
        width_px, height_px = self.px(item.w, "x"), self.px(item.h, "y")
        svg = custom_svg(item, max(width_px, 0.01), max(height_px, 0.01))
        identifier = _unique(f"{prefix}drawing-{item.sid}", identifiers)
        if svg is None:
            report.add(identifier, item, kind, "dropped", ["custom geometry without drawable paths"])
            return []
        data = svg.encode("utf-8")
        digest = hashlib.sha256(data).hexdigest()
        path = self.media_hashes.get(digest)
        if path is None:
            path = f"{self.figures}/drawing-s{len(self.reports):02d}-{item.sid}.svg"
            counter = 2
            while path in self.files:
                path = f"{self.figures}/drawing-s{len(self.reports):02d}-{item.sid}-{counter}.svg"
                counter += 1
            self.files[path] = data
            self.media_hashes[digest] = path
        margin = item.line_width * 4 if any(item.heads) else item.line_width
        mx, my = margin / SLIDE_WIDTH_PX * self.width, margin / SLIDE_HEIGHT_PX * self.height
        attributes = {
            "type": "image", "x": self.pct_x(item.x - mx), "y": self.pct_y(item.y - my),
            "w": self.pct_x(item.w + 2 * mx), "h": self.pct_y(item.h + 2 * my), **common,
        }
        notes = [f"{kind} drawn as the SVG {path}"]
        report.add(identifier, item, "drawing", "approximate", notes)
        lines = [f"::: overlay {{#{identifier} {_attributes(attributes)}}}", f"![]({path}){{fit=stretch}}", ":::"]
        if item.text is not None and not item.text.empty:
            label = Item(item.sid, item.name, "text", item.x, item.y, item.w, item.h, rotation=item.rotation,
                         origin=item.origin, text=item.text, notes=list(item.notes))
            label_common = {key: value for key, value in common.items() if key != "z"}
            label_common["z"] = common.get("z", "1")
            lines += [""] + self.overlay(label, int(label_common["z"]), _maybe_int(common.get("fragment")), report,
                                         {}, identifiers, "0")
        return lines


# ---------------------------------------------------------------- helpers


def _maybe_int(value: str | None) -> int | None:
    return int(value) if value is not None else None


def _cell_candidate(item: Item) -> bool:
    if abs(item.rotation) > 0.01:
        return False
    if item.kind == "text" and item.text is not None and not item.text.empty:
        return item.placeholder is not None or item.h > 0
    return item.kind == "picture" and item.image is not None and item.crop is None


def _fragment_for(item: Item, fragments: dict[str, int]) -> int | None:
    for identifier in (item.sid, *reversed(item.ancestors)):
        if item.origin == "slide" and identifier in fragments:
            return fragments[identifier]
    return None


def _format(value: float) -> str:
    text = f"{value:.2f}".rstrip("0").rstrip(".")
    return "0" if text in ("-0", "") else text


def _format_precise(value: float) -> str:
    return f"{value:.6f}".rstrip("0").rstrip(".") or "0"


def _attributes(values: dict[str, str]) -> str:
    return " ".join(f'{key}="{value}"' for key, value in values.items())


def _unique(identifier: str, used: set[str]) -> str:
    candidate, counter = identifier, 2
    while candidate in used:
        candidate = f"{identifier}-{counter}"
        counter += 1
    used.add(candidate)
    return candidate


def _alt(text: str) -> str:
    first = text.splitlines()[0] if text else ""
    return first.replace("[", "(").replace("]", ")").strip()


def _crop_fit(crop: tuple[float, float, float, float]) -> str:
    """``fit=cover`` with the object-position that shows the uncropped window."""
    left, top, right, bottom = crop
    focus_x = left / (left + right) * 100 if left + right > 0.001 else 50
    focus_y = top / (top + bottom) * 100 if top + bottom > 0.001 else 50
    return f'fit=cover focus="{_format(focus_x)} {_format(focus_y)}"'


def _title_text(text: TextBody) -> str:
    parts = []
    for paragraph in text.paragraphs:
        if paragraph.empty:
            continue
        parts.append(_inline(paragraph.runs, " "))
    return " ".join(parts).strip()


def _escape_heading(text: str) -> str:
    text = text.replace("{", r"\{").replace("}", r"\}").strip()
    return text or "---"


def _section_heading(name: str, used: set[str]) -> str:
    slug = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "section"
    identifier = _unique(slug, used)
    return f"# {_escape_heading(name)} {{#{identifier} .section}}"


def _picture_height_points(data: bytes, dpi: str | None) -> float | None:
    """A picture's natural height in points: PNG pixels at its DPI, or an EMF's frame."""
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        height = struct.unpack(">I", data[20:24])[0]
        try:
            resolution = float((dpi or "1200").replace(",", "."))
        except ValueError:
            resolution = 1200.0
        return height / resolution * 72 if resolution > 0 else None
    if len(data) >= 44 and data[40:44] == b" EMF":
        _, top, _, bottom = struct.unpack("<4i", data[24:40])  # rclFrame, in 0.01 mm
        return (bottom - top) / 2540 * 72 if bottom > top else None
    return None


_DISPLAY_ENVIRONMENTS = {
    "equation": None, "equation*": None, "displaymath": None, "math": None,
    "align": "aligned", "align*": "aligned", "flalign": "aligned", "flalign*": "aligned",
    "alignat": "alignedat", "alignat*": "alignedat", "gather": "gathered", "gather*": "gathered",
    "multline": "gathered", "multline*": "gathered", "eqnarray": "aligned", "eqnarray*": "aligned",
}


def iguanatex_latex(source: str) -> tuple[str | None, list[str]]:
    """The math of an IguanaTeX document, ready for ``\\[ ... \\]``, and notes about it.

    Returns ``None`` when the document is not a single equation: prose with
    inline math, TikZ, or several displays are left as the picture for review.
    """
    notes: list[str] = []
    begin, end = source.find("\\begin{document}"), source.rfind("\\end{document}")
    preamble = source[:begin] if begin >= 0 else ""
    body = source[begin + len("\\begin{document}"):end] if begin >= 0 and end > begin else source
    body = re.sub(r"(?<!\\)%.*", "", body).strip()
    body = re.sub(r"^\\(?:pagestyle|thispagestyle)\{[^}]*\}\s*", "", body).strip()
    for match in re.finditer(r"\\usepackage(?:\[[^\]]*\])?\{([^}]*)\}", preamble):
        unknown = [name.strip() for name in match.group(1).split(",") if name.strip() not in KATEX_PACKAGES]
        if unknown:
            notes.append("LaTeX package " + ", ".join(unknown) + " may use commands KaTeX lacks")
    macros = []
    for match in re.finditer(r"\\(?:re)?newcommand\*?\s*\{?\\[A-Za-z]+\}?(?:\[\d\])?(\{(?:[^{}]|\{(?:[^{}]|\{[^{}]*\})*\})*\})", preamble):
        macros.append(match.group(0).replace("command*", "command"))
    for match in re.finditer(r"\\DeclareMathOperator\*?\s*\{(\\[A-Za-z]+)\}\s*\{([^{}]*)\}", preamble):
        macros.append(f"\\newcommand{{{match.group(1)}}}{{\\operatorname{{{match.group(2)}}}}}")
    for match in re.finditer(r"\\def\s*\\[A-Za-z]+\s*(\{(?:[^{}]|\{[^{}]*\})*\})", preamble):
        macros.append(match.group(0))
    if "tikz" in preamble or "\\begin{tikzpicture}" in body:
        return None, ["IguanaTeX TikZ drawing kept as its picture"]
    inline = False
    math = None
    patterns = (r"\\\[(.*)\\\]", r"\$\$(.*)\$\$", r"\\\((.*)\\\)")
    for pattern in patterns:
        found = re.fullmatch(pattern, body, re.DOTALL)
        if found:
            math = found.group(1).strip()
            inline = pattern.startswith(r"\\\(")
            break
    if math is None:
        found = re.fullmatch(r"\$([^$]*)\$", body, re.DOTALL)
        if found:
            math, inline = found.group(1).strip(), True
    if math is None:
        found = re.fullmatch(r"\\begin\{([a-z]+\*?)\}(.*)\\end\{\1\}", body, re.DOTALL)
        if found and found.group(1) in _DISPLAY_ENVIRONMENTS:
            inner = found.group(2).strip()
            if found.group(1).startswith("alignat"):
                columns = re.match(r"\{\d+\}", inner)
                inner = inner[columns.end():] if columns else inner
            replacement = _DISPLAY_ENVIRONMENTS[found.group(1)]
            if replacement == "alignedat":
                replacement = "aligned"
            math = f"\\begin{{{replacement}}}{inner}\\end{{{replacement}}}" if replacement else inner
    if math is None:
        return None, [("IguanaTeX picture holds text or several equations, not a single equation; "
                       "its LaTeX source is in the PowerPoint file")]
    math = re.sub(r"\\(?:label|tag\*?)\{[^}]*\}|\\(?:nonumber|notag)\b", "", math).strip()
    if "\n\n" in math:
        math = re.sub(r"\n\s*\n", "\n", math)
    if inline:
        math = "\\textstyle " + math
    if macros:
        math = " ".join(macros) + "\n" + math
        notes.append("preamble macros copied into the equation")
    return math, notes


def _title_alignment(title: Item) -> str:
    """How PowerPoint aligns a title's text: left, center, or right."""
    return dominant_alignment(title.text) if title.text is not None and not title.text.empty else "left"
