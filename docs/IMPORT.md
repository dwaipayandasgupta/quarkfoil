# Import a PowerPoint presentation

`quarkfoil import` converts a PowerPoint `.pptx` file into an editable
Quarkfoil project:

```console
quarkfoil import lectures/superconducting-qubits.pptx --output quarkfoil/qubits
```

```text
quarkfoil/qubits/
├── superconducting-qubits.md           the deck
├── superconducting-qubits.import.json  what was converted, and how well
└── figures/                            pictures, videos, and drawings
```

The import is a deterministic first pass. It reproduces what the file states
exactly and lists everything it could only approximate, so that you, or an AI
assistant following [Use Quarkfoil with AI assistants](AGENT_CLI.md), can
refine the deck from a list instead of comparing every slide by eye.

The converter reads the package with the Python standard library. It needs
neither PowerPoint nor LibreOffice, and it never changes the source file.

## Media that browsers cannot show

Pictures and videos are named by what their bytes are, not by the extension
PowerPoint gave them: a photo stored as `image7.bin` or `photo.jfif` becomes
`image7.png` or `photo.jpg`. Formats that browsers cannot show are converted
with tools found on `PATH`:

| Format | Tool | Result |
|---|---|---|
| AVI, WMV, MOV, MKV, MPEG video | [FFmpeg](https://ffmpeg.org) | H.264 MP4 (or WebM) with a poster frame |
| TIFF pictures | FFmpeg | PNG |
| EMF and WMF metafiles | [Inkscape](https://inkscape.org) | SVG |

Install them with your package manager, for example
`sudo apt install ffmpeg inkscape`, `brew install ffmpeg` and
`brew install --cask inkscape`, or `winget install ffmpeg` and
`winget install Inkscape.Inkscape`. Without them the original file is copied,
marked `review`, and a warning says which tool to install; import again with
`--force` afterwards. Metafile renderers disagree with each other, so compare a
converted EMF with PowerPoint. Audio is not imported.

## What is converted

| PowerPoint | Quarkfoil |
|---|---|
| Slide order, sections, hidden slides | slides, sidebar sections, the Trash section |
| Title and title-slide layouts | slide headings and the Front page layout |
| Title plus one text placeholder; two side-by-side regions | layouts 1 and 1+1 |
| Anything else | layout 0 (or Free) with every object at its PowerPoint position |
| Text: bullets, numbering, levels, bold, italic, links, sub- and superscripts | Markdown |
| Native equations (Office Math) | LaTeX, inline or display |
| IguanaTeX equations | LaTeX from the source IguanaTeX stores with the picture, sized like the picture |
| Pen and highlighter ink | SVG drawings in `figures/`, from the recorded strokes |
| Pictures, including SVG versions | files in `figures/`; crops, mirroring, and elliptical clips are kept |
| Videos embedded in the file | video overlays with their poster frames |
| Rectangles, ellipses, callouts, braces, stars, arcs, and similar | native shapes with their fill, outline, dash, and labels |
| Lines, connectors, arrowheads, elbow connectors | arrows |
| Freeforms, curved connectors, block arrows, polygons | SVG drawings in `figures/` |
| Tables | Markdown tables |
| Groups and SmartArt | flattened into the objects they contain |
| Slide-master and layout decorations | locked overlays named `template-…` |
| Entrance animations on click | fragments, for objects and for paragraphs |
| Speaker notes | `::: notes` (omit them with `--no-notes`) |
| Footers | `defaults.footer` when shared, otherwise per slide |

Text sizes follow PowerPoint's point sizes, including its shrink-on-overflow
scaling, converted with the [resolved typography](AUTHORING.md#resolved-typography)
rules. Colors are resolved from the PowerPoint theme. The deck uses the
`scientific-light` or `scientific-dark` theme according to the slides'
backgrounds, and slides whose backgrounds differ carry their own color.

## The import report

The `.import.json` file lists, for every slide, the layout chosen and why, and
for every object its Quarkfoil ID, its PowerPoint name, and a fidelity:

| Fidelity | Meaning |
|---|---|
| `exact` | Reproduced from the PowerPoint data. Fit still depends on fonts: check the rendered slide. |
| `approximate` | Represented with a nearby Quarkfoil feature; `notes` says what differs. |
| `review` | Present but probably wrong, for example a picture format browsers cannot show. |
| `dropped` | Not in the deck; `notes` says what it was and where. |

The top-level `warnings` name files that browsers cannot show and that were
not converted, with the tool to install, and slide-wide losses such as exit
animations and motion paths. `diagnostics` repeats any problem the Quarkfoil
parser finds in the generated deck; it should be empty.

The report is not part of the presentation. `pack`, `export`, and `publish`
leave it behind.

## Known differences

- **Fonts.** Quarkfoil uses its theme fonts, so text may take more room than
  in PowerPoint. Boxes that PowerPoint never wraps receive 15% extra width.
- **Equations.** KaTeX sets math about 20% larger than Cambria Math at the same
  size, so equation-heavy regions are the first to overflow.
- **Titles.** Titles use the Quarkfoil title style but keep their left,
  centered, or right alignment: the alignment most titles share becomes
  `defaults.title-align`, and other slides carry `title-align`. When the
  PowerPoint title sits away from the top of the slide, or under a picture or
  filled shape, the slide uses the Free layout and keeps the title as a
  positioned overlay.
- **Shapes.** Presets without a Quarkfoil equivalent become SVG drawings or,
  for curved block arrows, native arcs. A few rare presets are dropped and
  reported. Gradients use their first color; patterns their foreground.
- **Charts and OLE objects.** Charts are reported, not drawn. Embedded objects
  use their preview picture. Equation Editor and MathType objects keep only
  that picture and are marked `review`: retype them as LaTeX.
- **Ink.** Strokes keep their color and pen width; pressure is averaged over
  each stroke rather than varying along it.
- **Animations.** Only entrance effects become fragments. Exit, emphasis, and
  motion effects are reported.
- **Aspect ratio.** Quarkfoil renders 16:9. A 4:3 deck keeps its positions as
  percentages and is reported for review.

Legacy binary `.ppt` files are not supported. Save them as `.pptx` from
PowerPoint or LibreOffice first.

## Writing into an existing folder

Like `quarkfoil pack`, import builds the project in a temporary folder beside
the destination and moves it into place only when it is complete. An existing
destination is reused and unrelated files in it survive. Re-importing an
unchanged presentation is harmless, but a file whose content would change is a
conflict reported by path, so edits made after a first import are never
overwritten silently. Pass `--force` to replace them.

`--name FILE.md` chooses the deck file name; the default is the PowerPoint file
name with `.md`.

## Refining the result

Open the deck in the editor, or hand it to an assistant:

```console
quarkfoil deck guide import
```

prints the refinement workflow for agents: read the report, start from dropped
and review objects, render each slide, and turn positioned slides into
structured layouts where the content allows. Render slides with
`quarkfoil deck render`, and compare them with a PDF exported from PowerPoint.
