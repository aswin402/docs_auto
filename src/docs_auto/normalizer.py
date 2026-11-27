from __future__ import annotations

import re
import zipfile
import zlib
from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.exceptions import OpcError
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Mm, Pt, RGBColor
from docx.text.paragraph import Paragraph
from lxml import etree

from docs_auto.config import LayoutConfig, PageSizeMm

_DATE_PREFIX_RE = re.compile(
    r"^(?:Date|Dated)\s*[:\-–—]\s*(.+)$",
    re.IGNORECASE,
)
_NUMERIC_DATE_RE = re.compile(
    r"^(\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{4}[./-]\d{1,2}[./-]\d{1,2})$"
)
_TEXT_DATE_RE = re.compile(
    r"^(?:\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,9},?\s+\d{4}|[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4})$"
)
_TO_RE = re.compile(r"^To\s*,?\s*$", re.IGNORECASE)
_SUBJECT_RE = re.compile(r"^(?:Subject|Sub|Ref)\s*:", re.IGNORECASE)
_SALUTATION_RE = re.compile(r"^(?:Respected|Dear)\b", re.IGNORECASE)
_CLOSING_RE = re.compile(
    r"^(?:Thanking you|Yours faithfully|Yours sincerely|Yours truly|Warm regards|Best regards|Regards)\b",
    re.IGNORECASE,
)
_FOR_COMPANY_RE = re.compile(r"^For\s+[A-Z0-9]")
_SIGNATORY_RE = re.compile(
    r"^(?:Authori[sz]ed\s+signatory|Director|Managing\s+Director|Proprietor|Partner)\b",
    re.IGNORECASE,
)
_SPECIMEN_RE = re.compile(r"^Specimen\s+signature\b", re.IGNORECASE)
_FIELD_LINE_RE = re.compile(
    r"^(?:Name|Signature|Designation|Mobile|Phone|Email)\s*:",
    re.IGNORECASE,
)

TWIPS_PER_EMU = 1 / 635.0


def _set_run_font_family(r_elem: OxmlElement, font_name: str) -> None:
    rpr = r_elem.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r_elem.insert(0, rpr)
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rstyle = rpr.find(qn("w:rStyle"))
        if rstyle is not None:
            rstyle.addnext(rfonts)
        else:
            rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), font_name)


def _clear_header_or_footer(part) -> None:
    part.is_linked_to_previous = False
    for tbl in list(part.tables):
        tbl._element.getparent().remove(tbl._element)
    paras = list(part.paragraphs)
    for p in paras[1:]:
        p._element.getparent().remove(p._element)
    if paras:
        p0 = paras[0]
        p0.text = ""
        for child in list(p0._p):
            p0._p.remove(child)


def _apply_page_setup(
    doc: DocxDocument,
    config: LayoutConfig,
    page_size: PageSizeMm,
) -> None:
    page_size.validate_margins(config.margins)
    doc.settings.odd_and_even_pages_header_footer = False
    for sec in doc.sections:
        sec.page_width = Mm(page_size.width)
        sec.page_height = Mm(page_size.height)
        sec.top_margin = Mm(config.margins.top)
        sec.bottom_margin = Mm(config.margins.bottom)
        sec.left_margin = Mm(config.margins.left)
        sec.right_margin = Mm(config.margins.right)
        sec.header_distance = Mm(0)
        sec.footer_distance = Mm(0)
        sec.different_first_page_header_footer = False

        _clear_header_or_footer(sec.header)
        _clear_header_or_footer(sec.footer)
        _clear_header_or_footer(sec.first_page_header)
        _clear_header_or_footer(sec.first_page_footer)
        _clear_header_or_footer(sec.even_page_header)
        _clear_header_or_footer(sec.even_page_footer)


_TBL_W_AFTER_TAGS = {
    qn("w:tblStyle"),
    qn("w:tblpPr"),
    qn("w:tblOverlap"),
    qn("w:bidiVisual"),
    qn("w:tblStyleRowBandSize"),
    qn("w:tblStyleColBandSize"),
}


def _insert_tbl_w(tbl_pr: OxmlElement, tbl_w: OxmlElement) -> None:
    insert_idx = 0
    for idx, child in enumerate(tbl_pr):
        if child.tag in _TBL_W_AFTER_TAGS:
            insert_idx = idx + 1
    tbl_pr.insert(insert_idx, tbl_w)


def _clamp_tables(
    doc: DocxDocument,
    config: LayoutConfig,
    page_size: PageSizeMm,
) -> None:
    max_width_emu = int(Mm(page_size.printable_width(config.margins)))
    max_width_twips = int(round(max_width_emu * TWIPS_PER_EMU))

    for tbl in doc.tables:
        row_totals: list[int] = []
        for row in tbl.rows:
            total = 0
            seen_in_row: set[int] = set()
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_in_row:
                    continue
                seen_in_row.add(tc_id)
                if cell.width is not None:
                    total += int(cell.width)
            if total > 0:
                row_totals.append(total)

        tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
        grid_cols = tbl_grid.findall(qn("w:gridCol")) if tbl_grid is not None else []
        grid_total_emu = sum(
            int(col.get(qn("w:w"), "0")) * 635 for col in grid_cols
        )
        current_emu = max(row_totals or [0], default=0)
        current_emu = max(current_emu, grid_total_emu)

        if current_emu > max_width_emu and current_emu > 0:
            scale = max_width_emu / current_emu
            tbl.autofit = False
            scaled_tcs: set[int] = set()
            for row in tbl.rows:
                for cell in row.cells:
                    tc_id = id(cell._tc)
                    if tc_id in scaled_tcs:
                        continue
                    scaled_tcs.add(tc_id)
                    if cell.width is not None:
                        cell.width = Emu(int(round(int(cell.width) * scale)))
            for col in grid_cols:
                w_val = int(col.get(qn("w:w"), "0"))
                if w_val > 0:
                    col.set(qn("w:w"), str(int(round(w_val * scale))))
            tbl_pr = tbl._tbl.tblPr
            if tbl_pr is not None:
                tbl_w = tbl_pr.find(qn("w:tblW"))
                if tbl_w is None:
                    tbl_w = OxmlElement("w:tblW")
                    _insert_tbl_w(tbl_pr, tbl_w)
                tbl_w.set(qn("w:w"), str(max_width_twips))
                tbl_w.set(qn("w:type"), "dxa")

        if config.mode == "letter":
            rgb = RGBColor.from_string(config.text_color_hex)
            styled_tcs: set[int] = set()
            for row in tbl.rows:
                for cell in row.cells:
                    tc_id = id(cell._tc)
                    if tc_id in styled_tcs:
                        continue
                    styled_tcs.add(tc_id)
                    for p in cell.paragraphs:
                        p.paragraph_format.line_spacing = config.line_spacing
                        for r in p.runs:
                            r.font.name = config.font_name
                            _set_run_font_family(r._r, config.font_name)
                            if r.font.size is None:
                                r.font.size = Pt(min(config.font_size_pt, 10.5))
                            if r.font.color.rgb is None:
                                r.font.color.rgb = rgb


def _configure_normal_style(doc: DocxDocument, config: LayoutConfig) -> None:
    try:
        normal = doc.styles["Normal"]
    except KeyError:
        return
    normal.font.name = config.font_name
    _set_run_font_family(normal._element, config.font_name)
    if config.mode == "letter":
        normal.font.size = Pt(config.font_size_pt)
        normal.font.color.rgb = RGBColor.from_string(config.text_color_hex)
        normal.paragraph_format.line_spacing = config.line_spacing


def _paragraph_has_non_text_content(p: Paragraph) -> bool:
    elem = p._p
    if elem.find(f".//{qn('w:drawing')}") is not None:
        return True
    if elem.find(f".//{qn('w:pict')}") is not None:
        return True
    if elem.find(f".//{qn('w:object')}") is not None:
        return True
    ppr = elem.find(qn("w:pPr"))
    if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
        return True
    for br in elem.findall(f".//{qn('w:br')}"):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def _extract_leading_date(text: str) -> str | None:
    stripped = text.strip()
    m = _DATE_PREFIX_RE.match(stripped)
    candidate = m.group(1).strip() if m else stripped
    if _NUMERIC_DATE_RE.match(candidate):
        return re.sub(r"[./]", "-", candidate)
    if m and _TEXT_DATE_RE.match(candidate):
        return candidate
    return None


def _is_heading_style(p: Paragraph) -> bool:
    name = p.style.name if p.style is not None else ""
    return name.startswith("Heading") or name == "Title"


def _style_paragraph_runs(
    p: Paragraph,
    config: LayoutConfig,
    *,
    force_bold: bool | None = None,
) -> None:
    rgb = RGBColor.from_string(config.text_color_hex)
    is_heading = _is_heading_style(p)
    for r in p.runs:
        r.font.name = config.font_name
        _set_run_font_family(r._r, config.font_name)
        if not is_heading:
            r.font.size = Pt(config.font_size_pt)
            r.font.color.rgb = rgb
            if force_bold is True and r.text.strip():
                r.bold = True
            elif force_bold is False:
                r.bold = False
    # Also normalize font family inside hyperlinks without disturbing link color
    for hl in p._p.findall(f".//{qn('w:hyperlink')}"):
        for r_elem in hl.findall(qn("w:r")):
            _set_run_font_family(r_elem, config.font_name)


def _normalize_letter_paragraphs(doc: DocxDocument, config: LayoutConfig) -> None:
    # Step 1: Collect body paragraphs and record blank-line boundaries before removal
    all_paras = list(doc.paragraphs)
    kept: list[tuple[Paragraph, bool]] = []
    saw_blank_before = False
    for p in all_paras:
        if not p.text.strip() and not _paragraph_has_non_text_content(p):
            saw_blank_before = True
            p._p.getparent().remove(p._p)
            continue
        kept.append((p, saw_blank_before))
        saw_blank_before = False

    if not kept:
        return

    in_address_block = False
    address_lines_seen = 0
    in_specimen_block = False
    saw_closing_or_for = False

    for idx, (p, had_blank_before) in enumerate(kept):
        text = p.text.strip()
        pf = p.paragraph_format
        pf.line_spacing = config.line_spacing
        pf.space_before = Pt(0)
        pf.space_after = Pt(10)

        # Normalize alignment: turn justified/default into crisp left, keep explicit center/right
        if p.alignment in (None, WD_ALIGN_PARAGRAPH.JUSTIFY):
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT

        _style_paragraph_runs(p, config, force_bold=False)

        # 1. Leading date line
        if idx == 0:
            formatted_date = _extract_leading_date(text)
            if formatted_date is not None:
                p.text = ""
                p.add_run(formatted_date)
                _style_paragraph_runs(p, config, force_bold=False)
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                pf.space_before = Pt(0)
                pf.space_after = Pt(4)
                continue

        # 2. Recipient address block ("To," + consecutive recipient lines)
        if _TO_RE.match(text):
            in_address_block = True
            address_lines_seen = 0
            pf.space_before = Pt(0)
            pf.space_after = Pt(1.0)
            continue

        if in_address_block:
            ends_address = (
                _SUBJECT_RE.match(text) is not None
                or _SALUTATION_RE.match(text) is not None
                or (address_lines_seen > 0 and had_blank_before)
                or address_lines_seen >= 6
            )
            if not ends_address:
                address_lines_seen += 1
                pf.space_before = Pt(0)
                pf.space_after = Pt(1.0)
                continue
            # Give the last address line generous separation before Subject/body (matching reference)
            if idx > 0:
                kept[idx - 1][0].paragraph_format.space_after = Pt(26)
            in_address_block = False

        # 3. Subject / Ref line
        if _SUBJECT_RE.match(text):
            pf.space_before = Pt(0)
            pf.space_after = Pt(12)
            continue

        # 4. Salutation
        if _SALUTATION_RE.match(text):
            pf.space_before = Pt(0)
            pf.space_after = Pt(12)
            continue

        # 5. Closing lines ("Thanking you,", "Yours faithfully,")
        if _CLOSING_RE.match(text):
            saw_closing_or_for = True
            pf.space_before = Pt(0)
            pf.space_after = Pt(1.0)
            continue

        # 6. "For <COMPANY>" line
        if _FOR_COMPANY_RE.match(text):
            saw_closing_or_for = True
            pf.space_before = Pt(12)
            pf.space_after = Pt(0)
            continue

        # 7. Signatory title block ("Authorised signatory / Director")
        if saw_closing_or_for and _SIGNATORY_RE.match(text):
            pf.space_before = Pt(64)
            pf.space_after = Pt(0)
            _style_paragraph_runs(p, config, force_bold=True)
            continue

        # 8. Specimen signature block
        if _SPECIMEN_RE.match(text):
            in_specimen_block = True
            pf.space_before = Pt(60)
            pf.space_after = Pt(12)
            _style_paragraph_runs(p, config, force_bold=True)
            continue

        if in_specimen_block and _FIELD_LINE_RE.match(text):
            pf.space_before = Pt(0)
            pf.space_after = Pt(1.0)
            continue
        in_specimen_block = False


def normalize_document(
    doc: DocxDocument,
    config: LayoutConfig,
    page_size: PageSizeMm,
) -> DocxDocument:
    """Normalize a python-docx Document in-place while preserving OOXML structure."""
    _apply_page_setup(doc, config, page_size)
    _configure_normal_style(doc, config)
    _clamp_tables(doc, config, page_size)
    if config.mode == "letter":
        _normalize_letter_paragraphs(doc, config)
    return doc


def normalize_docx(
    input_docx: Path,
    output_docx: Path,
    config: LayoutConfig,
    page_size: PageSizeMm,
) -> None:
    """Load input_docx, normalize in-place on a copy, and save to output_docx."""
    input_docx = Path(input_docx)
    if not input_docx.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {input_docx}")
    try:
        doc = Document(str(input_docx))
    except (
        zipfile.BadZipFile,
        OpcError,
        KeyError,
        ValueError,
        etree.XMLSyntaxError,
        zlib.error,
        EOFError,
    ) as exc:
        raise ValueError(f"Invalid DOCX file: {input_docx}") from exc

    normalize_document(doc, config, page_size)
    output_docx = Path(output_docx)
    output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx))
