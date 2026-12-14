"""Import presentations from other formats into editable Quarkfoil projects.

Each importer is a deterministic first pass: it writes a valid deck, the
assets it references, and a machine-readable report of everything it
approximated or left out, so that a person or an LLM agent can refine the
result with the ordinary ``quarkfoil deck`` workflow. Importers are loaded
only when ``quarkfoil import`` runs.
"""

from __future__ import annotations

import json
import shutil
import tempfile
from dataclasses import dataclass
from pathlib import Path, PurePosixPath

from ..exporter import _pack_conflicts, _publish
from ..parser import parse_deck
from ..paths import inside as _inside

FORMATS = {".pptx": "PowerPoint"}


class PresentationImportError(ValueError):
    """The source cannot be imported."""


@dataclass
class Imported:
    project: Path
    deck: Path
    report: Path
    summary: dict[str, int]
    warnings: list[str]
    diagnostics: list[str]


def report_name(deck_name: str) -> str:
    return PurePosixPath(deck_name).stem + ".import.json"


def _deck_name(source: Path, requested: str | None) -> str:
    name = requested or (source.stem + ".md")
    if not name.endswith((".md", ".markdown")):
        name += ".md"
    if PurePosixPath(name).name != name or name.startswith(".") or "\\" in name:
        raise PresentationImportError(f"--name must be a plain file name, not a path: {name}")
    return name


def import_presentation(
    source: Path,
    output: Path,
    *,
    name: str | None = None,
    force: bool = False,
    include_notes: bool = True,
) -> Imported:
    """Convert ``source`` into an editable project in ``output``.

    The project is assembled in a temporary sibling and published only when
    complete. An existing destination is reused: unrelated files survive, and
    a file whose content would change is a conflict unless ``force`` is set.
    """
    source = source.resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Presentation not found: {source}")
    suffix = source.suffix.lower()
    if suffix not in FORMATS:
        if suffix in (".ppt", ".pps", ".pot"):
            raise PresentationImportError(
                f"{source.name} is a legacy binary PowerPoint file; save it as .pptx in PowerPoint "
                "or LibreOffice first"
            )
        raise PresentationImportError(f"Unsupported format {suffix or '(none)'}; supported: {', '.join(FORMATS)}")
    destination = output.resolve()
    if destination.exists() and not destination.is_dir():
        raise FileExistsError(f"Import destination is not a directory: {destination}")
    deck_name = _deck_name(source, name)

    from .ooxml import Package, PackageError
    from .pptx import Converter

    # Media conversions run beside the destination, which has room for the
    # project anyway; a system temporary directory may be a small RAM disk.
    destination.parent.mkdir(parents=True, exist_ok=True)
    scratch = Path(tempfile.mkdtemp(prefix=f".{destination.name}-media-", dir=destination.parent))
    try:
        with Package(source) as package:
            result = Converter(package, deck_name, include_notes=include_notes, scratch=scratch).convert(source.name)
    except PackageError as error:
        raise PresentationImportError(str(error)) from error
    finally:
        shutil.rmtree(scratch, ignore_errors=True)

    deck_text = result.files[deck_name].decode("utf-8")
    diagnostics = [
        f"{item.level}: {item.message}" + (f" (slide {item.slide})" if item.slide else "")
        for item in parse_deck(deck_text).diagnostics
    ]
    report = dict(result.report)
    report["diagnostics"] = diagnostics
    files = dict(result.files)
    report_file = report_name(deck_name)
    files[report_file] = (json.dumps(report, indent=2, ensure_ascii=False) + "\n").encode("utf-8")

    temporary = Path(tempfile.mkdtemp(prefix=f".{destination.name}-", dir=destination.parent))
    try:
        for relative, data in files.items():
            target = temporary / relative
            if not _inside(temporary, target):  # pragma: no cover - names are generated
                raise PresentationImportError(f"Refusing to write outside the project: {relative}")
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
        if destination.exists() and not force:
            conflicts = _pack_conflicts(temporary, destination)
            if conflicts:
                listing = ", ".join(conflicts[:5]) + (", ..." if len(conflicts) > 5 else "")
                raise FileExistsError(
                    "Destination already holds different files; pass --force to replace them: " + listing
                )
        _publish(temporary, destination)
    finally:
        shutil.rmtree(temporary, ignore_errors=True)
    summary = dict(report["summary"]["objects"])  # type: ignore[index]
    return Imported(
        destination, destination / deck_name, destination / report_file, summary,
        list(report["warnings"]), diagnostics,  # type: ignore[arg-type]
    )
