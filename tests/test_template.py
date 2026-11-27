from pathlib import Path
import pytest
from docx import Document

from docs_auto.config import default_letterhead_path
from docs_auto.template import (
    apply_letterhead_header,
    read_pdf_page_size_mm,
    render_letterhead_png,
)


def test_read_pdf_page_size_mm_a4():
    size = read_pdf_page_size_mm(default_letterhead_path())
    assert size.width == pytest.approx(210.0, abs=0.5)
    assert size.height == pytest.approx(297.0, abs=0.5)


def test_render_letterhead_png_caches_by_sha256(tmp_path: Path):
    png1 = render_letterhead_png(default_letterhead_path(), cache_dir=tmp_path, dpi=150)
    assert png1.is_file()
    assert png1.suffix == ".png"
    mtime1 = png1.stat().st_mtime_ns
    png2 = render_letterhead_png(default_letterhead_path(), cache_dir=tmp_path, dpi=150)
    assert png2 == png1
    assert png2.stat().st_mtime_ns == mtime1


def test_apply_letterhead_header_embeds_behind_doc_anchor(tmp_path: Path):
    size = read_pdf_page_size_mm(default_letterhead_path())
    png = render_letterhead_png(default_letterhead_path(), cache_dir=tmp_path, dpi=150)
    doc = Document()
    doc.add_paragraph("Hello letterhead")
    apply_letterhead_header(doc, png, size)
    out = tmp_path / "with_lh.docx"
    doc.save(out)

    reloaded = Document(out)
    hdr_xml = reloaded.sections[0].header._element.xml
    assert 'behindDoc="1"' in hdr_xml
    assert 'relativeFrom="page"' in hdr_xml
    assert reloaded.sections[0].different_first_page_header_footer is False


def test_corrupt_pdf_raises_value_error(tmp_path: Path):
    from docs_auto.pdf_builder import overlay_pdf_on_letterhead

    bad_pdf = tmp_path / "bad.pdf"
    bad_pdf.write_bytes(b"not a pdf")
    with pytest.raises(ValueError, match="Invalid PDF"):
        read_pdf_page_size_mm(bad_pdf)
    with pytest.raises(ValueError, match="Invalid PDF"):
        overlay_pdf_on_letterhead(bad_pdf, default_letterhead_path(), tmp_path / "out.pdf")

