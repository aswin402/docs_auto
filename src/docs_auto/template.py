from __future__ import annotations

import hashlib
import os
import subprocess
import tempfile
from pathlib import Path

from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm
from pypdf import PdfReader
from pypdf.errors import PyPdfError

from docs_auto.config import PageSizeMm

POINTS_TO_MM = 25.4 / 72.0


def read_pdf_page_size_mm(pdf_path: Path) -> PageSizeMm:
    """Read width and height in millimeters from page 0 MediaBox of a PDF."""
    try:
        reader = PdfReader(str(pdf_path))
        if reader.is_encrypted:
            raise ValueError(f"Invalid PDF file (encrypted): {pdf_path}")
        if not reader.pages:
            raise ValueError(f"Invalid PDF file (no pages): {pdf_path}")
        box = reader.pages[0].mediabox
    except PyPdfError as exc:
        raise ValueError(f"Invalid PDF file: {pdf_path}") from exc
    width_mm = float(box.width) * POINTS_TO_MM
    height_mm = float(box.height) * POINTS_TO_MM
    return PageSizeMm(width=width_mm, height=height_mm)


def _default_cache_dir() -> Path:
    xdg = os.environ.get("XDG_CACHE_HOME")
    base = Path(xdg) if xdg else Path.home() / ".cache"
    candidate = base / "docs_auto"
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        return candidate
    except OSError:
        fallback = Path(tempfile.gettempdir()) / "docs_auto_cache"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


def render_letterhead_png(
    pdf_path: Path,
    cache_dir: Path | None = None,
    dpi: int = 300,
) -> Path:
    """Render page 1 of a letterhead PDF to a SHA-256 cached PNG via pdftoppm."""
    pdf_path = Path(pdf_path)
    if not pdf_path.is_file():
        raise FileNotFoundError(f"Letterhead PDF not found: {pdf_path}")

    digest = hashlib.sha256(pdf_path.read_bytes()).hexdigest()[:16]
    target_dir = Path(cache_dir) if cache_dir is not None else _default_cache_dir()
    target_dir.mkdir(parents=True, exist_ok=True)
    cached_png = target_dir / f"{digest}_{dpi}dpi.png"
    if cached_png.is_file():
        return cached_png

    with tempfile.TemporaryDirectory(dir=target_dir) as tmp_dir:
        prefix = Path(tmp_dir) / "letterhead"
        proc = subprocess.run(
            [
                "pdftoppm",
                "-png",
                "-r",
                str(dpi),
                "-f",
                "1",
                "-l",
                "1",
                "-singlefile",
                str(pdf_path),
                str(prefix),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        rendered = Path(f"{prefix}.png")
        if proc.returncode != 0 or not rendered.is_file():
            raise RuntimeError(
                f"pdftoppm failed (code {proc.returncode}): {proc.stderr.strip()}"
            )
        os.replace(rendered, cached_png)
    return cached_png


def _inline_to_behind_page_anchor(inline: OxmlElement) -> OxmlElement:
    """Convert a <wp:inline> drawing element to a full-page behind-text <wp:anchor>."""
    anchor = OxmlElement("wp:anchor")
    anchor.set("distT", "0")
    anchor.set("distB", "0")
    anchor.set("distL", "0")
    anchor.set("distR", "0")
    anchor.set("simplePos", "0")
    anchor.set("relativeHeight", "0")
    anchor.set("behindDoc", "1")
    anchor.set("locked", "1")
    anchor.set("layoutInCell", "1")
    anchor.set("allowOverlap", "1")

    simple_pos = OxmlElement("wp:simplePos")
    simple_pos.set("x", "0")
    simple_pos.set("y", "0")
    anchor.append(simple_pos)

    for tag in ("wp:positionH", "wp:positionV"):
        pos = OxmlElement(tag)
        pos.set("relativeFrom", "page")
        offset = OxmlElement("wp:posOffset")
        offset.text = "0"
        pos.append(offset)
        anchor.append(pos)

    extent = inline.find(qn("wp:extent"))
    if extent is not None:
        anchor.append(extent)

    effect_extent = OxmlElement("wp:effectExtent")
    for attr in ("l", "t", "r", "b"):
        effect_extent.set(attr, "0")
    anchor.append(effect_extent)

    anchor.append(OxmlElement("wp:wrapNone"))

    doc_pr = inline.find(qn("wp:docPr"))
    if doc_pr is not None:
        doc_pr.set("name", "LetterheadBackground")
        anchor.append(doc_pr)

    cnv = inline.find(qn("wp:cNvGraphicFramePr"))
    if cnv is not None:
        anchor.append(cnv)

    graphic = inline.find(qn("a:graphic"))
    if graphic is not None:
        anchor.append(graphic)

    return anchor


def apply_letterhead_header(
    doc: DocxDocument,
    png_path: Path,
    page_size: PageSizeMm,
) -> None:
    """Embed a full-bleed behind-text letterhead PNG in every section header."""
    doc.settings.odd_and_even_pages_header_footer = False
    for section in doc.sections:
        section.different_first_page_header_footer = False
        section.header_distance = Mm(0)
        section.footer_distance = Mm(0)

        header = section.header
        header.is_linked_to_previous = False
        for para in list(header.paragraphs)[1:]:
            para._element.getparent().remove(para._element)
        p = header.paragraphs[0]
        p.text = ""
        p.paragraph_format.space_before = 0
        p.paragraph_format.space_after = 0

        run = p.add_run()
        run.add_picture(
            str(png_path),
            width=Mm(page_size.width),
            height=Mm(page_size.height),
        )
        drawing = run._r.find(qn("w:drawing"))
        if drawing is None:
            raise RuntimeError("Failed to create header drawing element.")
        inline = drawing.find(qn("wp:inline"))
        if inline is None:
            raise RuntimeError("Expected wp:inline element inside header drawing.")
        anchor = _inline_to_behind_page_anchor(inline)
        drawing.replace(inline, anchor)
