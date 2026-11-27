from __future__ import annotations

import base64
from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt, RGBColor

from docs_auto.config import LayoutConfig, MarginsMm, PageSizeMm
from docs_auto.normalizer import normalize_docx

A4 = PageSizeMm(width=210.0, height=297.0)

# Minimal valid 1x1 PNG bytes
TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def _build_auth_letter_fixture(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("Date: 26.11.2026")
    doc.add_paragraph("To,")
    doc.add_paragraph("")
    doc.add_paragraph("The Commercial Tax and Registration Department,")
    doc.add_paragraph("Central Division, Ward 4,")
    doc.add_paragraph("Sample City – 560001.")
    doc.add_paragraph("")
    p_sub = doc.add_paragraph()
    r_sub = p_sub.add_run(
        "Subject: Authorisation letter for Mr. Alex Rivera to attend GST compliance matters on behalf of ACME EXAMPLE PRIVATE LIMITED"
    )
    r_sub.bold = True
    doc.add_paragraph("Respected Sir/Madam,")

    p_body1 = doc.add_paragraph()
    p_body1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body1.add_run("We, ")
    r_co = p_body1.add_run("ACME EXAMPLE PRIVATE LIMITED")
    r_co.bold = True
    p_body1.add_run(" (GSTIN: 29ABCDE1234F1Z5) hereby authorise")

    p_body2 = doc.add_paragraph()
    p_body2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r_name = p_body2.add_run("Mr. Alex Rivera")
    r_name.bold = True
    p_body2.add_run(
        " (Consultant) to represent the company before your office for GST compliance related work."
    )

    doc.add_paragraph("We request you to kindly extend your cooperation to him.")
    doc.add_paragraph("Thanking you,")
    doc.add_paragraph("Yours faithfully,")
    doc.add_paragraph("")
    p_for = doc.add_paragraph()
    p_for.add_run("For ")
    r_for = p_for.add_run("ACME EXAMPLE PRIVATE LIMITED")
    r_for.bold = True
    doc.add_paragraph("")

    p_sig = doc.add_paragraph()
    r_sig1 = p_sig.add_run("Authorised signatory")
    r_sig1.add_break()
    p_sig.add_run("Director")
    doc.add_paragraph("")
    doc.add_paragraph("")

    p_spec = doc.add_paragraph()
    r_spec = p_spec.add_run("Specimen signature of the authorised person:")
    r_spec.bold = True
    doc.add_paragraph("Name: Alex Rivera")
    doc.add_paragraph("Signature: ")
    doc.save(path)


def test_letter_mode_formats_date_address_subject_and_signature(tmp_path: Path):
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    _build_auth_letter_fixture(src)

    cfg = LayoutConfig(mode="letter")
    normalize_docx(src, dst, cfg, A4)

    out = Document(dst)
    sec = out.sections[0]
    assert sec.page_width.mm == pytest.approx(210.0, abs=0.5)
    assert sec.page_height.mm == pytest.approx(297.0, abs=0.5)
    assert sec.top_margin.mm == pytest.approx(cfg.margins.top, abs=0.5)
    assert sec.bottom_margin.mm == pytest.approx(cfg.margins.bottom, abs=0.5)
    assert sec.left_margin.mm == pytest.approx(cfg.margins.left, abs=0.5)
    assert sec.right_margin.mm == pytest.approx(cfg.margins.right, abs=0.5)

    texts = [p.text for p in out.paragraphs]
    assert "" not in texts
    assert texts[0] == "26-11-2026"
    assert out.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT

    # Blank line after To, removed and tight spacing on address lines
    assert texts[1] == "To,"
    assert texts[2] == "The Commercial Tax and Registration Department,"
    assert out.paragraphs[1].paragraph_format.space_after <= Pt(2)
    assert out.paragraphs[2].paragraph_format.space_after <= Pt(2)

    # Reference style: clean regular weight in Subject/body, bold only on signatory & specimen
    sub_para = next(p for p in out.paragraphs if p.text.startswith("Subject:"))
    assert all(not r.bold for r in sub_para.runs if r.text.strip())

    body_para = next(p for p in out.paragraphs if "GSTIN:" in p.text)
    for r in body_para.runs:
        assert r.font.name == "Lato"
        assert r.font.size == Pt(11)
        if r.text.strip():
            assert not r.bold

    # Signatory preserves <w:br/>, has tall wet-stamp gap and bold runs
    sig_para = next(p for p in out.paragraphs if "Authorised signatory" in p.text)
    assert "<w:br" in sig_para._element.xml
    assert sig_para.paragraph_format.space_before >= Pt(60)
    assert all(r.bold for r in sig_para.runs if r.text.strip())

    # Specimen signature heading has tall gap above and stays bold
    spec_para = next(p for p in out.paragraphs if "Specimen signature" in p.text)
    assert spec_para.paragraph_format.space_before >= Pt(55)
    assert all(r.bold for r in spec_para.runs if r.text.strip())


def test_preserve_mode_keeps_alignment_blanks_and_fonts(tmp_path: Path):
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p1.add_run("NOTICE")
    r1.font.size = Pt(16)
    r1.font.color.rgb = RGBColor(0xAA, 0x00, 0x00)
    doc.add_paragraph("")
    doc.add_paragraph("Body line.")
    doc.save(src)

    cfg = LayoutConfig(mode="preserve")
    normalize_docx(src, dst, cfg, A4)

    out = Document(dst)
    assert len(out.paragraphs) == 3
    assert out.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert out.paragraphs[0].runs[0].font.size == Pt(16)
    assert out.paragraphs[0].runs[0].font.color.rgb == RGBColor(0xAA, 0x00, 0x00)
    assert out.paragraphs[1].text == ""
    assert out.sections[0].top_margin.mm == pytest.approx(cfg.margins.top, abs=0.5)


def test_strips_existing_headers_and_footers_on_all_sections(tmp_path: Path):
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    doc.sections[0].page_width = Inches(8.5)
    doc.sections[0].page_height = Inches(11.0)
    doc.sections[0].header.paragraphs[0].text = "OLD HEADER"
    doc.sections[0].footer.paragraphs[0].text = "OLD FOOTER"
    doc.add_paragraph("Page 1")
    sec2 = doc.add_section()
    sec2.header.is_linked_to_previous = False
    sec2.header.paragraphs[0].text = "OLD HEADER 2"
    doc.add_paragraph("Page 2")
    doc.save(src)

    normalize_docx(src, dst, LayoutConfig(), A4)
    out = Document(dst)
    assert len(out.sections) == 2
    for sec in out.sections:
        assert sec.page_width.mm == pytest.approx(210.0, abs=0.5)
        assert sec.page_height.mm == pytest.approx(297.0, abs=0.5)
        assert "".join(p.text for p in sec.header.paragraphs).strip() == ""
        assert "".join(p.text for p in sec.footer.paragraphs).strip() == ""


def test_preserves_inline_images_hyperlinks_and_clamps_wide_tables(tmp_path: Path):
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    img = tmp_path / "stamp.png"
    img.write_bytes(TINY_PNG)

    doc = Document()
    p_img = doc.add_paragraph()
    p_img.add_run().add_picture(str(img), width=Mm(20))

    # Add hyperlink element
    p_link = doc.add_paragraph()
    rel_id = doc.part.relate_to(
        "https://example.com",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel_id)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "Example Link"
    r.append(t)
    hyperlink.append(r)
    p_link._p.append(hyperlink)

    # Add wide table (220 mm > 168 mm printable width)
    tbl = doc.add_table(rows=1, cols=2)
    tbl.autofit = False
    for cell in tbl.rows[0].cells:
        cell.width = Mm(110)
        cell.text = "Wide cell"

    doc.save(src)
    normalize_docx(src, dst, LayoutConfig(mode="letter"), A4)

    out = Document(dst)
    body_xml = out.element.body.xml
    assert "a:blip" in body_xml
    assert "w:hyperlink" in body_xml

    out_tbl = out.tables[0]
    total_mm = sum(cell.width.mm for cell in out_tbl.rows[0].cells)
    assert total_mm <= A4.printable_width(MarginsMm()) + 0.5


def test_corrupt_and_empty_docx(tmp_path: Path):
    bad = tmp_path / "corrupt.docx"
    bad.write_bytes(b"not a zip file")
    with pytest.raises(ValueError, match="Invalid DOCX"):
        normalize_docx(bad, tmp_path / "bad_out.docx", LayoutConfig(), A4)

    empty = tmp_path / "empty.docx"
    Document().save(empty)
    empty_out = tmp_path / "empty_out.docx"
    normalize_docx(empty, empty_out, LayoutConfig(), A4)
    assert empty_out.is_file()


def test_merged_table_cells_are_not_over_shrunk(tmp_path: Path):
    src = tmp_path / "merged.docx"
    dst = tmp_path / "merged_out.docx"
    doc = Document()
    tbl = doc.add_table(rows=2, cols=3)
    tbl.autofit = False
    for row in tbl.rows:
        for cell in row.cells:
            cell.width = Mm(50)
    merged = tbl.cell(0, 0).merge(tbl.cell(0, 2))
    merged.width = Mm(150)
    merged.text = "Merged header"
    doc.save(src)

    normalize_docx(src, dst, LayoutConfig(mode="letter"), A4)
    out = Document(dst)
    out_tc = out.tables[0].cell(0, 0)
    assert out_tc.width.mm == pytest.approx(150.0, abs=1.0)


def test_ooxml_ordering_rfonts_and_tblw(tmp_path: Path):
    src = tmp_path / "order.docx"
    dst = tmp_path / "order_out.docx"
    doc = Document()

    # Hyperlink run with <w:rStyle w:val="Hyperlink"/>
    p = doc.add_paragraph()
    rel_id = doc.part.relate_to(
        "https://example.com",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), rel_id)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rstyle = OxmlElement("w:rStyle")
    rstyle.set(qn("w:val"), "Hyperlink")
    rpr.append(rstyle)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = "Link"
    r.append(t)
    hl.append(r)
    p._p.append(hl)

    # Wide table with <w:tblBorders> present in tblPr
    tbl = doc.add_table(rows=1, cols=2)
    tbl.autofit = False
    for cell in tbl.rows[0].cells:
        cell.width = Mm(110)
    tbl_pr = tbl._tbl.tblPr
    for child in list(tbl_pr):
        if child.tag == qn("w:tblW"):
            tbl_pr.remove(child)
    tbl_pr.append(OxmlElement("w:tblBorders"))
    doc.save(src)

    normalize_docx(src, dst, LayoutConfig(mode="letter"), A4)
    out = Document(dst)

    hl_rpr = out.paragraphs[0]._p.find(f".//{qn('w:hyperlink')}/{qn('w:r')}/{qn('w:rPr')}")
    tags = [c.tag for c in hl_rpr]
    assert tags.index(qn("w:rStyle")) < tags.index(qn("w:rFonts"))

    out_tbl_pr = out.tables[0]._tbl.tblPr
    tbl_tags = [c.tag for c in out_tbl_pr]
    assert tbl_tags.index(qn("w:tblW")) < tbl_tags.index(qn("w:tblBorders"))


def test_clears_header_ppr_and_disables_odd_even_headers(tmp_path: Path):
    src = tmp_path / "hdr.docx"
    dst = tmp_path / "hdr_out.docx"
    doc = Document()
    doc.settings.odd_and_even_pages_header_footer = True
    hp = doc.sections[0].header.paragraphs[0]
    hp.text = "Old bordered header"
    ppr = hp._p.get_or_add_pPr()
    ppr.append(OxmlElement("w:pBdr"))
    doc.add_paragraph("Body")
    doc.save(src)

    normalize_docx(src, dst, LayoutConfig(), A4)
    out = Document(dst)
    assert out.settings.odd_and_even_pages_header_footer is False
    assert "w:pBdr" not in out.sections[0].header._element.xml


def test_corrupt_xml_inside_docx_raises_value_error(tmp_path: Path):
    import zipfile

    bad_xml = tmp_path / "bad_xml.docx"
    src = tmp_path / "ok.docx"
    Document().save(src)
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(bad_xml, "w") as zout:
        for item in zin.infolist():
            data = b"<w:document><broken" if item.filename == "word/document.xml" else zin.read(item.filename)
            zout.writestr(item, data)

    with pytest.raises(ValueError, match="Invalid DOCX"):
        normalize_docx(bad_xml, tmp_path / "out.docx", LayoutConfig(), A4)

