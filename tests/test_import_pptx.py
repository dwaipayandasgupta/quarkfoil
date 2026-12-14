from __future__ import annotations

from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
import json
from pathlib import Path
import tempfile
import unittest
from unittest import mock
from xml.etree import ElementTree as ET
import zipfile

from scientific_slides import main, media
from scientific_slides.importers import PresentationImportError, import_presentation
from scientific_slides.importers import inkml, omml
from scientific_slides.importers.pptx import iguanatex_latex
from scientific_slides.importers.ooxml import Color, Theme, resolve_color
from scientific_slides.parser import parse_deck

NS = (
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
)
MATH_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15\xc4\x89"
    b"\x00\x00\x00\rIDATx\x9cc\xf8\xcf\xc0\xf0\x1f\x00\x05\x00\x01\xff\x89\x99=\x1d\x00\x00\x00\x00IEND\xaeB`\x82"
)

THEME = f"""<a:theme {NS} name="Test"><a:themeElements><a:clrScheme name="Test">
<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>
<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
</a:clrScheme><a:fontScheme name="Test"><a:majorFont><a:latin typeface="Arial"/></a:majorFont>
<a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme><a:fmtScheme name="Test">
<a:fillStyleLst/><a:lnStyleLst><a:ln w="6350"/><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst>
<a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>"""

MASTER = f"""<p:sldMaster {NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="838200" y="365125"/><a:ext cx="10515600" cy="1325563"/></a:xfrm></p:spPr></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4351338"/></a:xfrm></p:spPr></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="4" name="Logo bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="6658000"/><a:ext cx="12192000" cy="200000"/></a:xfrm><a:prstGeom prst="rect"/>
<a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>
</p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3"
 accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst/><p:txStyles>
<p:titleStyle><a:lvl1pPr><a:buNone/><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle>
<p:bodyStyle><a:lvl1pPr><a:buChar char="&#8226;"/><a:defRPr sz="2400"/></a:lvl1pPr>
<a:lvl2pPr><a:buChar char="&#8226;"/><a:defRPr sz="2000"/></a:lvl2pPr></p:bodyStyle>
<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>"""

LAYOUT = f"""<p:sldLayout {NS} type="obj"><p:cSld name="Title and content"><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>
</p:spTree></p:cSld></p:sldLayout>"""

TITLE_LAYOUT = f"""<p:sldLayout {NS} type="title"><p:cSld name="Title slide"><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
</p:spTree></p:cSld></p:sldLayout>"""


def shape(sid: int, name: str, body: str, *, x=0, y=0, w=1000000, h=500000, ph: str = "", extra: str = "",
          geometry: str = "", text_box: bool = True) -> str:
    xfrm = "" if ph and not (x or y) else f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr{" txBox=\"1\"" if text_box and not ph else ""}/>'
        f"<p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr>{xfrm}{geometry}{extra}</p:spPr>"
        f'<p:txBody><a:bodyPr/><a:lstStyle/>{body}</p:txBody></p:sp>'
    )


def paragraph(text: str, *, level: int = 0, bold: bool = False, size: int | None = None) -> str:
    attributes = (' b="1"' if bold else "") + (f' sz="{size}"' if size else "")
    level_attribute = f'<a:pPr lvl="{level}"/>' if level else ""
    return f'<a:p>{level_attribute}<a:r><a:rPr lang="en-US"{attributes}/><a:t>{text}</a:t></a:r></a:p>'


def math_paragraph(omml_xml: str, display: bool = True) -> str:
    inner = f'<m:oMathPara {MATH_NS}><m:oMath>{omml_xml}</m:oMath></m:oMathPara>' if display else (
        f'<m:oMath {MATH_NS}>{omml_xml}</m:oMath>'
    )
    return (
        '<a:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">'
        f'<a14:m>{inner}</a14:m></mc:Choice><mc:Fallback><a:r><a:t>[equation picture]</a:t></a:r></mc:Fallback>'
        "</mc:AlternateContent></a:p>"
    )


def slide(tree: str, *, hidden: bool = False, timing: str = "") -> str:
    show = ' show="0"' if hidden else ""
    return (
        f"<p:sld {NS}{show}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/>"
        f"</p:nvGrpSpPr><p:grpSpPr/>{tree}</p:spTree></p:cSld>{timing}</p:sld>"
    )


def relationships(entries: list[tuple[str, str, str]]) -> str:
    body = "".join(
        f'<Relationship Id="{rid}" Type="{REL}/{kind}" Target="{target}"'
        + (' TargetMode="External"' if target.startswith("http") else "") + "/>"
        for rid, kind, target in entries
    )
    return f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>'


def build_pptx(path: Path, slides: list[dict], *, size=(12192000, 6858000), sections: str = "", core_title: str = "",
               parts: dict[str, bytes | str] | None = None) -> None:
    """Write a minimal but complete .pptx: theme, master, layouts, slides, notes, and media."""
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        ids = "".join(f'<p:sldId id="{256 + index}" r:id="rId{index + 10}"/>' for index in range(len(slides)))
        extension = (
            '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
            f'<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">{sections}</p14:sectionLst>'
            "</p:ext></p:extLst>"
        ) if sections else ""
        archive.writestr(
            "ppt/presentation.xml",
            f'<p:presentation {NS}><p:sldMasterIdLst/><p:sldIdLst>{ids}</p:sldIdLst>'
            f'<p:sldSz cx="{size[0]}" cy="{size[1]}"/><p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr>'
            f"</p:defaultTextStyle>{extension}</p:presentation>",
        )
        archive.writestr(
            "ppt/_rels/presentation.xml.rels",
            relationships([(f"rId{index + 10}", "slide", f"slides/slide{index + 1}.xml") for index in range(len(slides))]),
        )
        archive.writestr("ppt/theme/theme1.xml", THEME)
        archive.writestr("ppt/slideMasters/slideMaster1.xml", MASTER)
        archive.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", relationships([("rId1", "theme", "../theme/theme1.xml")]))
        for index, layout in enumerate((LAYOUT, TITLE_LAYOUT), start=1):
            archive.writestr(f"ppt/slideLayouts/slideLayout{index}.xml", layout)
            archive.writestr(
                f"ppt/slideLayouts/_rels/slideLayout{index}.xml.rels",
                relationships([("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")]),
            )
        archive.writestr("ppt/media/image1.png", PNG)
        for name, data in (parts or {}).items():
            archive.writestr(name, data)
        for index, item in enumerate(slides, start=1):
            archive.writestr(f"ppt/slides/slide{index}.xml", item["xml"])
            rels = [("rId1", "slideLayout", f"../slideLayouts/slideLayout{item.get('layout', 1)}.xml"),
                    ("rId2", "image", "../media/image1.png")]
            rels += item.get("rels", [])
            if item.get("notes"):
                rels.append(("rId9", "notesSlide", f"../notesSlides/notesSlide{index}.xml"))
                archive.writestr(
                    f"ppt/notesSlides/notesSlide{index}.xml",
                    f"<p:notes {NS}><p:cSld><p:spTree>"
                    + shape(2, "Notes", paragraph(item["notes"]), ph='<p:ph type="body" idx="1"/>')
                    + "</p:spTree></p:cSld></p:notes>",
                )
            archive.writestr(f"ppt/slides/_rels/slide{index}.xml.rels", relationships(rels))
        if core_title:
            archive.writestr(
                "docProps/core.xml",
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                f'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>{core_title}</dc:title>'
                "<dc:creator>Test Author</dc:creator></cp:coreProperties>",
            )


def omml_latex(xml: str) -> str:
    element = ET.fromstring(f"<m:oMath {MATH_NS}>{xml}</m:oMath>")
    return omml.convert(element).latex


def run(text: str) -> str:
    return f"<m:r><m:t>{text}</m:t></m:r>"


class OmmlTests(unittest.TestCase):
    def test_math_alphanumerics_become_letters_and_commands(self) -> None:
        self.assertEqual(omml_latex(run("𝐸=ℏ𝜔") + run("𝑛")), r"E=\hbar\omega n")
        self.assertEqual(omml_latex(run("𝐀𝛀")), r"\mathbf{A}\mathbf{\Omega}")
        self.assertEqual(omml_latex(run("ℋ∆")), r"\mathcal{H}\Delta")

    def test_structures(self) -> None:
        fraction = f"<m:f><m:num>{run('1')}</m:num><m:den>{run('2𝐶')}</m:den></m:f>"
        self.assertEqual(omml_latex(fraction), r"\frac{1}{2C}")
        script = f"<m:sSubSup><m:e>{run('𝐸')}</m:e><m:sub>{run('𝐽')}</m:sub><m:sup>{run('2')}</m:sup></m:sSubSup>"
        self.assertEqual(omml_latex(script), "E_{J}^{2}")
        ket = f'<m:d><m:dPr><m:begChr m:val="|"/><m:endChr m:val="⟩"/></m:dPr><m:e>{run("𝜓")}</m:e></m:d>'
        self.assertEqual(omml_latex(ket), r"\left| \psi \right\rangle")
        nary = (f'<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>{run("𝑛")}</m:sub><m:sup/>'
                f"<m:e>{run('𝑥')}</m:e></m:nary>")
        self.assertEqual(omml_latex(nary), r"\sum_{n} x")
        root = f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{run("2")}</m:e></m:rad>'
        self.assertEqual(omml_latex(root), r"\sqrt{2}")
        accent = f'<m:acc><m:accPr><m:chr m:val="̂"/></m:accPr><m:e>{run("𝑞")}</m:e></m:acc>'
        self.assertEqual(omml_latex(accent), r"\hat{q}")

    def test_upright_function_names(self) -> None:
        function = (f'<m:func><m:fName><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>cos</m:t></m:r></m:fName>'
                    f"<m:e>{run('𝜑')}</m:e></m:func>")
        self.assertEqual(omml_latex(function), r"\cos{\varphi}")
        upright = '<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>eff</m:t></m:r>'
        self.assertEqual(omml_latex(upright), r"\mathrm{eff}")

    def test_equation_array_alignment_and_escapes(self) -> None:
        array = f"<m:eqArr><m:e>{run('𝑎&amp;=𝑏')}</m:e><m:e>{run('&amp;=𝑐')}</m:e></m:eqArr>"
        self.assertEqual(omml_latex(array), r"\begin{aligned}a&=b \\ &=c\end{aligned}")
        self.assertEqual(omml_latex(run("{𝑥}&amp;%")), r"\{x\}\&\%")

    def test_unknown_letters_are_set_as_text(self) -> None:
        self.assertEqual(omml_latex(run("ó")), r"\text{ó}")


INK = """<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions>
<inkml:context xml:id="ctx0"><inkml:inkSource xml:id="inkSrc0"><inkml:traceFormat>
<inkml:channel name="X" type="integer" units="cm"/><inkml:channel name="Y" type="integer" units="cm"/>
<inkml:channel name="F" type="integer" max="32767" units="dev"/></inkml:traceFormat><inkml:channelProperties>
<inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/></inkml:channelProperties>
</inkml:inkSource></inkml:context><inkml:brush xml:id="br0"><inkml:brushProperty name="width" value="0.2" units="cm"/>
<inkml:brushProperty name="color" value="#00AA00"/></inkml:brush></inkml:definitions>
<inkml:trace contextRef="#ctx0" brushRef="#br0">0 0 16384,'100'0'0,"-100"100"0</inkml:trace></inkml:ink>"""

IGUANATEX = (
    "\\documentclass{article}&#xA;\\usepackage{amsmath,braket}&#xA;\\newcommand{\\Hp}{H_\\text{P}}&#xA;"
    "\\pagestyle{empty}&#xA;\\begin{document}&#xA;\\begin{align*} \\Hp &amp;= \\ket{0} \\end{align*}&#xA;\\end{document}"
)


class MediaTests(unittest.TestCase):
    def test_formats_come_from_the_bytes(self) -> None:
        self.assertEqual(media.sniff(PNG), "png")
        self.assertEqual(media.sniff(b"\xff\xd8\xff\xe0\x00\x10JFIF"), "jpg")
        self.assertEqual(media.sniff(b"RIFF\x00\x00\x00\x00AVI LIST"), "avi")
        self.assertEqual(media.sniff(b"MM\x00*\x00\x00"), "tiff")
        self.assertEqual(media.sniff(b"\x01\x00\x00\x00" + b"\x00" * 36 + b" EMF"), "emf")
        self.assertIsNone(media.sniff(b"plain text"))

    def test_metafile_svg_gets_a_view_box(self) -> None:
        svg = media.scalable_svg(b'<svg width="25.4mm" height="12.7mm"><g/></svg>')
        self.assertIn(b'viewBox="0 0 96.000 48.000"', svg)
        unchanged = b'<svg viewBox="0 0 1 1" width="2"/>'
        self.assertEqual(media.scalable_svg(unchanged), unchanged)

    def test_import_encoding_needs_no_ffprobe(self) -> None:
        suffix, arguments = media.encoding_plan({"libx264"})
        self.assertEqual(suffix, ".mp4")
        self.assertEqual(arguments[arguments.index("-pix_fmt") + 1], "yuv420p")
        self.assertEqual(media.encoding_plan(set())[0], ".webm")


class InkTests(unittest.TestCase):
    def test_trace_differences(self) -> None:
        # Explicit, then first differences, then second differences.
        points = inkml.decode_trace("10 20,'5'-5,'5'-5,\"0\"1,1 1", 2)
        self.assertEqual(points, [[10, 20], [15, 15], [20, 10], [25, 6], [31, 3]])

    def test_strokes_become_svg_with_pressure_width(self) -> None:
        ink = inkml.read(ET.fromstring(INK))
        self.assertEqual(ink.bounds(), (0, 0, 100, 100))
        self.assertAlmostEqual(ink.strokes[0].scale, 1.0, places=3)
        document, margin = inkml.svg(ink)
        self.assertAlmostEqual(margin, 100, places=1)
        self.assertIn('stroke="#00AA00"', document)
        self.assertIn('stroke-width="200.0"', document)
        self.assertIn('viewBox="0 0 300.0 300.0"', document)


class IguanaTexTests(unittest.TestCase):
    def test_display_environments_and_macros(self) -> None:
        source = ET.fromstring(f'<t v="{IGUANATEX}"/>').get("v")
        latex, notes = iguanatex_latex(source)
        self.assertEqual(latex, "\\newcommand{\\Hp}{H_\\text{P}}\n\\begin{aligned}\\Hp &= \\ket{0}\\end{aligned}")
        self.assertIn("preamble macros copied into the equation", notes)

    def test_inline_and_rejected_sources(self) -> None:
        self.assertEqual(iguanatex_latex("\\begin{document}$x^2$\\end{document}")[0], "\\textstyle x^2")
        self.assertIsNone(iguanatex_latex("\\begin{document}Text and $x$\\end{document}")[0])
        latex, notes = iguanatex_latex("\\usepackage{physics}\\begin{document}\\[\\dv{f}{x}\\]\\end{document}")
        self.assertEqual(latex, "\\dv{f}{x}")
        self.assertIn("physics", notes[0])


class ColorTests(unittest.TestCase):
    def test_scheme_color_with_luminance_transforms(self) -> None:
        theme = Theme(ET.fromstring(THEME))
        element = ET.fromstring(
            '<a:schemeClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="bg1">'
            '<a:lumMod val="50000"/></a:schemeClr>'
        )
        color = resolve_color(element, theme, {"bg1": "lt1"})
        self.assertIsInstance(color, Color)
        self.assertEqual(color.hex(), "#808080")


class ImportTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name).resolve()
        self.source = self.root / "talk.pptx"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def standard_deck(self) -> None:
        title = shape(2, "Title 1", paragraph("Opening"), ph='<p:ph type="ctrTitle"/>')
        subtitle = shape(3, "Subtitle 2", paragraph("A subtitle"), ph='<p:ph type="subTitle" idx="1"/>',
                         x=1000000, y=4000000)
        body = shape(3, "Content 2", paragraph("First point", bold=True) + paragraph("Detail", level=1)
                     + math_paragraph(run("𝐸=𝑚") + f"<m:sSup><m:e>{run('𝑐')}</m:e><m:sup>{run('2')}</m:sup></m:sSup>"),
                     ph='<p:ph idx="1"/>')
        heading = shape(2, "Title 1", paragraph("Two columns"), ph='<p:ph type="title"/>')
        left = shape(4, "Left text", paragraph("Left words"), x=838200, y=1825625, w=5000000, h=4000000)
        picture = (
            '<p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture 4" descr="A dot"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="rId2"/><a:stretch/></p:blipFill><p:spPr><a:xfrm><a:off x="6500000" y="1825625"/>'
            '<a:ext cx="4800000" cy="4000000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic>'
        )
        canvas_title = shape(2, "Title 1", paragraph("Canvas"), ph='<p:ph type="title"/>')
        box = shape(6, "Box", paragraph("Inside"), x=1000000, y=2000000, w=3000000, h=1500000, text_box=False,
                    geometry='<a:prstGeom prst="roundRect"/>',
                    extra='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="25400"><a:solidFill>'
                          '<a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="dash"/></a:ln>')
        connector = (
            '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="7" name="Arrow"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>'
            '<a:xfrm flipH="1"><a:off x="5000000" y="2000000"/><a:ext cx="2000000" cy="1000000"/></a:xfrm>'
            '<a:prstGeom prst="straightConnector1"/><a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill>'
            '<a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>'
        )
        equation_box = shape(8, "Equation", math_paragraph(f"<m:f><m:num>{run('𝑎')}</m:num><m:den>{run('𝑏')}</m:den></m:f>"),
                             x=8000000, y=4000000, w=2000000, h=800000)
        arrow_preset = shape(9, "Block arrow", "<a:p/>", x=1000000, y=5000000, w=2000000, h=600000, text_box=False,
                             geometry='<a:prstGeom prst="rightArrow"/>',
                             extra='<a:solidFill><a:srgbClr val="FFC000"/></a:solidFill>')
        timing = (
            '<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" nodeType="mainSeq">'
            '<p:childTnLst><p:par><p:cTn id="3"><p:childTnLst><p:par><p:cTn id="4"><p:childTnLst>'
            '<p:par><p:cTn id="5" presetClass="entr" nodeType="clickEffect"><p:childTnLst><p:set><p:cBhvr>'
            '<p:tgtEl><p:spTgt spid="8"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par>'
            "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq>"
            "</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"
        )
        hidden = shape(2, "Title 1", paragraph("Backup"), ph='<p:ph type="title"/>')
        sections = (
            '<p14:section name="Introduction" id="{A}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section>'
            '<p14:section name="Main part" id="{B}"><p14:sldIdLst><p14:sldId id="257"/><p14:sldId id="258"/>'
            "</p14:sldIdLst></p14:section>"
        )
        build_pptx(self.source, [
            {"xml": slide(title + subtitle), "layout": 2},
            {"xml": slide(heading + body), "notes": "Say $5 &amp; more"},
            {"xml": slide(heading + left + picture)},
            {"xml": slide(canvas_title + box + connector + equation_box + arrow_preset, timing=timing)},
            {"xml": slide(hidden, hidden=True), "notes": "hidden"},
        ], sections=sections, core_title="Imported talk")

    def imported(self, **options):
        result = import_presentation(self.source, self.root / "project", **options)
        text = result.deck.read_text(encoding="utf-8")
        report = json.loads(result.report.read_text(encoding="utf-8"))
        return result, text, report

    def test_import_writes_a_valid_deck_with_figures_and_report(self) -> None:
        self.standard_deck()
        result, text, report = self.imported()
        self.assertEqual(result.deck.name, "talk.md")
        self.assertEqual(parse_deck(text).diagnostics, [])
        self.assertEqual(report["diagnostics"], [])
        self.assertTrue((result.project / "figures" / "image1.png").is_file())
        self.assertEqual((result.project / "figures" / "image1.png").read_bytes(), PNG)
        self.assertIn("title: Imported talk", text)
        self.assertIn("author: Test Author", text)
        self.assertIn("figures: figures", text)
        self.assertEqual(report["format"], "quarkfoil-import-report")
        self.assertEqual(len(report["slides"]), 5)
        self.assertTrue(text.endswith("\n") and "\r" not in text)

    def test_layouts_text_and_equations(self) -> None:
        self.standard_deck()
        _, text, report = self.imported()
        self.assertIn("# Opening {.layout-front}", text)
        self.assertIn("## A subtitle", text)
        self.assertIn("## Two columns {.layout-1}", text)
        self.assertIn('::: core {font-size="1em"}', text)
        self.assertIn("- **First point**\n  - Detail", text)
        self.assertIn("\\[\nE=mc^{2}\n\\]", text)
        self.assertIn(".layout-1-1", text)
        self.assertIn('![A dot](figures/image1.png){fit=contain}', text)
        layouts = [entry["layout"] for entry in report["slides"]]
        self.assertEqual(layouts[:4], ["front", "1", "1-1", "0"])

    def test_shapes_arrows_equations_and_fragments(self) -> None:
        self.standard_deck()
        _, text, report = self.imported()
        canvas = text.split("## Canvas", 1)[1].split("\n---\n", 1)[0]
        self.assertIn('shape="rounded-rectangle"', canvas)
        self.assertIn('fill="#ff0000" stroke="#00ff00" stroke-width="2.67" stroke-style="dash"', canvas)
        # flipH swaps the horizontal ends: the arrow runs right to left.
        self.assertIn('type="arrow" x1="57.41" y1="29.16" x2="41.01" y2="43.74" heads="end" stroke="#0000ff"', canvas)
        self.assertRegex(canvas, r'#equation-8 type="equation"[^\n]*fragment="0"')
        self.assertIn("\\[\n\\frac{a}{b}\n\\]", canvas)
        self.assertIn("figures/drawing-s04-9.svg", canvas)
        svg = (self.root / "project" / "figures" / "drawing-s04-9.svg").read_text(encoding="utf-8")
        self.assertIn('fill="#ffc000"', svg)
        # The master's decorative bar appears on every slide, locked, as a template object.
        self.assertIn('#template-shape-4 type="shape"', canvas)
        self.assertIn('locked="true"', canvas)
        objects = {entry["id"]: entry for entry in report["slides"][3]["objects"]}
        self.assertEqual(objects["arrow-7"]["fidelity"], "exact")
        self.assertEqual(objects["drawing-9"]["fidelity"], "approximate")

    def test_notes_sections_and_hidden_slides(self) -> None:
        self.standard_deck()
        _, text, _ = self.imported()
        self.assertIn("# Introduction {#introduction .section}", text)
        self.assertIn("# Main part {#main-part .section}", text)
        self.assertIn("::: notes\nSay \\$5 & more\n:::", text)
        trash = text.split("# Trash {#quarkfoil-trash .section .trash}", 1)[1]
        self.assertIn("## Backup {.layout-1 .trashed}", trash)
        _, without, _ = self.imported(force=True, include_notes=False)
        self.assertNotIn("::: notes", without)

    def test_reimport_conflicts_and_force(self) -> None:
        self.standard_deck()
        result, _, _ = self.imported()
        unrelated = result.project / "keep.txt"
        unrelated.write_text("mine", encoding="utf-8")
        import_presentation(self.source, result.project)  # Identical output: no conflict.
        result.deck.write_text("edited\n", encoding="utf-8")
        with self.assertRaisesRegex(FileExistsError, "talk.md"):
            import_presentation(self.source, result.project)
        self.assertEqual(result.deck.read_text(encoding="utf-8"), "edited\n")
        import_presentation(self.source, result.project, force=True)
        self.assertNotEqual(result.deck.read_text(encoding="utf-8"), "edited\n")
        self.assertEqual(unrelated.read_text(encoding="utf-8"), "mine")
        self.assertEqual([path.name for path in self.root.iterdir() if path.name.startswith(".")], [])

    def test_rejects_other_inputs(self) -> None:
        legacy = self.root / "old.ppt"
        legacy.write_bytes(b"\xd0\xcf\x11\xe0")
        with self.assertRaisesRegex(PresentationImportError, "legacy binary"):
            import_presentation(legacy, self.root / "out")
        broken = self.root / "broken.pptx"
        broken.write_bytes(b"not a zip")
        with self.assertRaisesRegex(PresentationImportError, "Not a PowerPoint"):
            import_presentation(broken, self.root / "out")
        self.standard_deck()
        (self.root / "file").write_text("x", encoding="utf-8")
        with self.assertRaises(FileExistsError):
            import_presentation(self.source, self.root / "file")
        with self.assertRaisesRegex(PresentationImportError, "plain file name"):
            import_presentation(self.source, self.root / "out", name="../escape.md")
        self.assertFalse((self.root / "out").exists())

    def test_title_moves_to_an_overlay_when_a_panel_covers_it(self) -> None:
        heading = shape(2, "Title 1", paragraph("Hidden by a panel"), ph='<p:ph type="title"/>')
        panel = shape(5, "Panel", "<a:p/>", x=0, y=0, w=6096000, h=6858000, text_box=False,
                      geometry='<a:prstGeom prst="rect"/>', extra='<a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill>')
        body = shape(3, "Content 2", paragraph("Words"), ph='<p:ph idx="1"/>')
        build_pptx(self.source, [{"xml": slide(panel + heading + body)}])
        _, text, report = self.imported()
        self.assertIn("## Hidden by a panel {.layout-free}", text)
        self.assertLess(text.index("#shape-5"), text.index("#title-text"))
        self.assertIn("cover the title", report["slides"][0]["layout_reason"])

    def test_cropped_and_mirrored_picture_uses_an_exact_svg_frame(self) -> None:
        picture = (
            '<p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="rId2"/><a:srcRect l="10000" t="20000" r="30000" b="0"/><a:stretch/></p:blipFill>'
            '<p:spPr><a:xfrm flipH="1"><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>'
            '<a:prstGeom prst="ellipse"/></p:spPr></p:pic>'
        )
        build_pptx(self.source, [{"xml": slide(picture)}])
        result, text, report = self.imported()
        self.assertIn("figures/image1-framed.svg){fit=stretch}", text)
        svg = (result.project / "figures" / "image1-framed.svg").read_text(encoding="utf-8")
        self.assertIn('viewBox="0.1 0.2 0.6 0.8"', svg)
        self.assertIn("scale(-1 1)", svg)
        self.assertIn("<clipPath", svg)
        self.assertIn("data:image/png;base64,", svg)
        notes = next(entry for entry in report["slides"][0]["objects"] if entry["id"] == "image-5")["notes"][0]
        self.assertIn("crop and mirroring and ellipse clip", notes)

    def picture(self, sid: int, rid: str, extra: str = "", nv: str = "<p:nvPr/>") -> str:
        return (
            f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="Picture {sid}"/><p:cNvPicPr/>{nv}</p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch/></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="1219200" y="685800"/><a:ext cx="2438400" cy="1371600"/></a:xfrm>'
            f'<a:prstGeom prst="rect"/></p:spPr></p:pic>{extra}'
        )

    def test_pictures_are_named_by_their_real_format(self) -> None:
        jpeg = b"\xff\xd8\xff\xe0\x00\x10JFIF\x00" + b"\x00" * 32
        build_pptx(self.source, [{"xml": slide(self.picture(5, "rId3") + self.picture(6, "rId4")),
                                  "rels": [("rId3", "image", "../media/image7.bin"), ("rId4", "image", "../media/photo.jfif")]}],
                   parts={"ppt/media/image7.bin": PNG, "ppt/media/photo.jfif": jpeg})
        result, text, _ = self.imported()
        self.assertIn("(figures/image7.png)", text)
        self.assertIn("(figures/photo.jpg)", text)
        self.assertFalse((result.project / "figures" / "image7.bin").exists())

    def test_videos_are_converted_with_ffmpeg_or_flagged(self) -> None:
        avi = b"RIFF\x00\x00\x00\x00AVI LIST" + b"\x00" * 64
        video = (
            '<p:pic><p:nvPicPr><p:cNvPr id="5" name="Movie"/><p:cNvPicPr/><p:nvPr><a:videoFile r:link="rId3"/>'
            '<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}">'
            '<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId3"/>'
            '</p:ext></p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip/><a:stretch/></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2438400" cy="1371600"/></a:xfrm></p:spPr></p:pic>'
        )
        build_pptx(self.source, [{"xml": slide(video), "rels": [("rId3", "video", "../media/media1.avi")]}],
                   parts={"ppt/media/media1.avi": avi})

        def convert(source: Path, directory: Path, stem: str) -> tuple[Path, Path]:
            self.assertEqual(source.read_bytes(), avi)
            (directory / f"{stem}.mp4").write_bytes(b"mp4")
            (directory / f"{stem}-poster.jpg").write_bytes(b"jpg")
            return directory / f"{stem}.mp4", directory / f"{stem}-poster.jpg"

        with mock.patch("scientific_slides.media.convert_video", side_effect=convert):
            result, text, report = self.imported()
        self.assertIn('src="figures/media1.mp4"', text)
        self.assertIn('poster="figures/media1-poster.jpg"', text)
        self.assertFalse((result.project / "figures" / "media1.avi").exists())
        entry = next(item for item in report["slides"][0]["objects"] if item["kind"] == "video")
        self.assertEqual(entry["fidelity"], "approximate")
        self.assertIn("AVI video converted for browsers with FFmpeg", entry["notes"])

        with mock.patch("shutil.which", return_value=None):
            result, text, report = self.imported(force=True)
        self.assertIn('src="figures/media1.avi"', text)
        entry = next(item for item in report["slides"][0]["objects"] if item["kind"] == "video")
        self.assertEqual(entry["fidelity"], "review")
        self.assertTrue(any("need ffmpeg, which is not installed" in warning or "needs ffmpeg" in warning
                            for warning in report["warnings"]), report["warnings"])

    def test_ink_is_drawn_from_its_strokes(self) -> None:
        ink = (
            '<p:contentPart xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:id="rId3">'
            '<p14:nvContentPartPr><p14:cNvPr id="7" name="Ink 7"/><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr>'
            '<p14:xfrm><a:off x="360000" y="360000"/><a:ext cx="36000" cy="36000"/></p14:xfrm></p:contentPart>'
        )
        build_pptx(self.source, [{"xml": slide(ink), "rels": [("rId3", "customXml", "../ink/ink1.xml")]}],
                   parts={"ppt/ink/ink1.xml": INK})
        result, text, report = self.imported()
        entry = next(item for item in report["slides"][0]["objects"] if item["kind"] == "ink")
        self.assertEqual((entry["id"], entry["fidelity"]), ("ink-7", "approximate"))
        svg = (result.project / "figures" / "ink-s01-7.svg").read_text(encoding="utf-8")
        self.assertIn('stroke="#00AA00"', svg)
        self.assertIn("figures/ink-s01-7.svg){fit=stretch}", text)
        self.assertEqual(parse_deck(text).diagnostics, [])

    def test_iguanatex_pictures_become_latex_and_equation_objects_are_flagged(self) -> None:
        tagged = '<p:nvPr><p:custDataLst><p:tags r:id="rId5"/></p:custDataLst></p:nvPr>'
        ole = (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="8" name="Object 8"/><p:cNvGraphicFramePr/><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="3000000"/><a:ext cx="1000000" cy="500000"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
            '<p:oleObj progId="Equation.DSMT4" r:id="rId6"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/>'
            '<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch/></p:blipFill>'
            '<p:spPr/></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>'
        )
        tags = (f'<p:tagLst {NS}><p:tag name="LATEXADDIN" val="{IGUANATEX}"/>'
                '<p:tag name="IGUANATEXSIZE" val="20"/></p:tagLst>')
        build_pptx(self.source, [{"xml": slide(self.picture(5, "rId2", nv=tagged) + ole),
                                  "rels": [("rId5", "tags", "../tags/tag1.xml")]}],
                   parts={"ppt/tags/tag1.xml": tags})
        _, text, report = self.imported()
        self.assertIn('::: overlay {#equation-5 type="equation"', text)
        self.assertIn("\\begin{aligned}\\Hp &= \\ket{0}\\end{aligned}", text)
        self.assertEqual(parse_deck(text).diagnostics, [])
        objects = {entry["id"]: entry for entry in report["slides"][0]["objects"]}
        self.assertEqual(objects["equation-5"]["fidelity"], "approximate")
        self.assertEqual(objects["image-8"]["fidelity"], "review")
        self.assertIn("retype it as LaTeX", objects["image-8"]["notes"][0])

    def test_title_alignment_becomes_a_deck_default_and_slide_overrides(self) -> None:
        def titled(text: str, align: str) -> dict:
            body = f'<a:p><a:pPr algn="{align}"/><a:r><a:t>{text}</a:t></a:r></a:p>'
            return {"xml": slide(shape(2, "Title", body, ph='<p:ph type="title"/>'))}

        build_pptx(self.source, [titled("One", "ctr"), titled("Two", "ctr"), titled("Three", "r")])
        _, text, report = self.imported()
        self.assertIn("defaults:\n  title-align: center", text)
        self.assertIn("## One {.layout-1}", text)
        self.assertIn('## Three {.layout-1 title-align="right"}', text)
        self.assertEqual(parse_deck(text).diagnostics, [])
        self.assertTrue(all(slide_report["layout"] == "1" for slide_report in report["slides"]))

    def test_cli_reports_and_fails_cleanly(self) -> None:
        self.standard_deck()
        output, errors = StringIO(), StringIO()
        with redirect_stdout(output), redirect_stderr(errors):
            status = main(["import", str(self.source), "--output", str(self.root / "cli")])
        self.assertEqual(status, 0, errors.getvalue())
        self.assertIn("Import report:", output.getvalue())
        self.assertIn("quarkfoil deck guide import", output.getvalue())
        with redirect_stdout(StringIO()), redirect_stderr(errors):
            status = main(["import", str(self.root / "missing.pptx"), "--output", str(self.root / "cli")])
        self.assertEqual(status, 1)
        self.assertIn("quarkfoil import:", errors.getvalue())


if __name__ == "__main__":
    unittest.main()
