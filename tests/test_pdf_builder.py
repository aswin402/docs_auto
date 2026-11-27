from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pytest
from docx import Document
from pypdf import PdfReader

from docs_auto.config import default_letterhead_path
from docs_auto.pdf_builder import (
    convert_docx_batch_to_pdf,
    overlay_pdf_on_letterhead,
)


def _make_docx(path: Path, paragraphs: list[str], *, page_break_after_first: bool = False) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    for idx, text in enumerate(paragraphs):
        doc.add_paragraph(text)
        if page_break_after_first and idx == 0:
            doc.add_page_break()
    doc.save(path)
    return path


def test_convert_batch_handles_duplicate_stems_and_preserves_order(tmp_path: Path):
    p1 = _make_docx(tmp_path / "a" / "letter.docx", ["Alpha document content"])
    p2 = _make_docx(tmp_path / "b" / "letter.docx", ["Beta document content"])
    out_dir = tmp_path / "pdfs"

    pdfs = convert_docx_batch_to_pdf([p1, p2], out_dir)
    assert len(pdfs) == 2
    assert pdfs[0] != pdfs[1]
    assert "Alpha document content" in (PdfReader(pdfs[0]).pages[0].extract_text() or "")
    assert "Beta document content" in (PdfReader(pdfs[1]).pages[0].extract_text() or "")


def test_concurrent_soffice_invocations_do_not_clash(tmp_path: Path):
    p1 = _make_docx(tmp_path / "one.docx", ["Concurrent one"])
    p2 = _make_docx(tmp_path / "two.docx", ["Concurrent two"])

    with ThreadPoolExecutor(max_workers=2) as pool:
        f1 = pool.submit(convert_docx_batch_to_pdf, [p1], tmp_path / "out1")
        f2 = pool.submit(convert_docx_batch_to_pdf, [p2], tmp_path / "out2")
        r1 = f1.result()
        r2 = f2.result()

    assert len(r1) == 1 and r1[0].is_file()
    assert len(r2) == 1 and r2[0].is_file()


def test_overlay_pdf_on_letterhead_multipage_and_selectable_text(tmp_path: Path):
    src = _make_docx(
        tmp_path / "multi.docx",
        ["First page selectable text", "Second page selectable text"],
        page_break_after_first=True,
    )
    content_pdf = convert_docx_batch_to_pdf([src], tmp_path / "raw")[0]
    out_pdf = tmp_path / "nested" / "final.pdf"

    pages = overlay_pdf_on_letterhead(content_pdf, default_letterhead_path(), out_pdf)
    assert pages == 2
    assert out_pdf.is_file()

    reader = PdfReader(out_pdf)
    assert len(reader.pages) == 2
    assert float(reader.pages[0].mediabox.width) == pytest.approx(595.2, abs=1.0)
    assert float(reader.pages[0].mediabox.height) == pytest.approx(841.92, abs=1.0)
    assert "First page selectable text" in (reader.pages[0].extract_text() or "")
    assert "Second page selectable text" in (reader.pages[1].extract_text() or "")
