from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from pypdf import PdfReader

from docs_auto.pipeline import render_batch, render_document


def _make_letter_docx(path: Path, body: str = "We hereby authorise Mr. Test.") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.add_paragraph("Date: 26.11.2026")
    doc.add_paragraph("To,")
    doc.add_paragraph("Recipient Office, Chennai.")
    doc.add_paragraph("Subject: Test Letter")
    doc.add_paragraph(body)
    doc.save(path)
    return path


def test_render_document_both_formats_default_output_dir(tmp_path: Path):
    sample = _make_letter_docx(tmp_path / "sample.docx")
    orig_bytes = sample.read_bytes()

    result = render_document(sample)
    assert result.docx_path == (tmp_path / "output" / "sample.docx").resolve()
    assert result.pdf_path == (tmp_path / "output" / "sample.pdf").resolve()
    assert result.docx_path.is_file()
    assert result.pdf_path.is_file()
    assert result.pages == 1
    assert result.elapsed_ms >= 0
    assert sample.read_bytes() == orig_bytes

    reloaded = Document(result.docx_path)
    assert 'behindDoc="1"' in reloaded.sections[0].header._element.xml
    pdf_text = PdfReader(result.pdf_path).pages[0].extract_text() or ""
    assert "26-11-2026" in pdf_text
    assert "We hereby authorise Mr. Test." in pdf_text


def test_render_document_blocks_in_place_overwrite_unless_flag(tmp_path: Path):
    sample = _make_letter_docx(tmp_path / "sample.docx")

    with pytest.raises(ValueError, match="overwrite"):
        render_document(sample, output_dir=tmp_path)

    res = render_document(sample, output_dir=tmp_path, overwrite=True)
    assert res.docx_path == sample.resolve()
    assert res.pdf_path == (tmp_path / "sample.pdf").resolve()


def test_render_document_format_docx_only_and_pdf_only(tmp_path: Path):
    sample = _make_letter_docx(tmp_path / "sample.docx")

    res_docx = render_document(sample, output_dir=tmp_path / "d", output_format="docx")
    assert res_docx.docx_path is not None and res_docx.docx_path.is_file()
    assert res_docx.pdf_path is None
    assert res_docx.pages is None

    res_pdf = render_document(sample, output_dir=tmp_path / "p", output_format="pdf")
    assert res_pdf.docx_path is None
    assert res_pdf.pdf_path is not None and res_pdf.pdf_path.is_file()
    assert res_pdf.pages == 1


def test_render_document_custom_template_docx(tmp_path: Path):
    sample = _make_letter_docx(tmp_path / "sample.docx", body="Custom template body")
    tpl_path = tmp_path / "custom_tpl.docx"
    tpl = Document()
    tpl.sections[0].header.paragraphs[0].text = "CUSTOM HEADER MARKER"
    tpl.add_paragraph("DELETE ME PLACEHOLDER")
    tpl.save(tpl_path)

    out_dir = tmp_path / "out_tpl"
    res = render_document(sample, output_dir=out_dir, template_docx=tpl_path)
    assert res.docx_path is not None and res.docx_path.is_file()
    assert res.pdf_path is not None and res.pdf_path.is_file()

    out_doc = Document(res.docx_path)
    body_text = "\n".join(p.text for p in out_doc.paragraphs)
    assert "DELETE ME PLACEHOLDER" not in body_text
    assert "Custom template body" in body_text
    assert "CUSTOM HEADER MARKER" in out_doc.sections[0].header.paragraphs[0].text

    pdf_text = PdfReader(res.pdf_path).pages[0].extract_text() or ""
    assert "CUSTOM HEADER MARKER" in pdf_text
    assert "Custom template body" in pdf_text


def test_render_batch_skips_lock_files_handles_recursive_and_isolates_errors(tmp_path: Path):
    in_dir = tmp_path / "batch_in"
    _make_letter_docx(in_dir / "a.docx", body="Root letter alpha")
    _make_letter_docx(in_dir / "~$a.docx", body="Temp lock file")
    _make_letter_docx(in_dir / "sub" / "a.docx", body="Nested letter beta")
    bad = in_dir / "bad.docx"
    bad.write_bytes(b"corrupted content")

    out_dir = tmp_path / "batch_out"
    res = render_batch(in_dir, out_dir, recursive=True)

    assert len(res.succeeded) == 2
    assert len(res.failed) == 1
    assert "bad.docx" in res.failed[0]["input_docx"]

    root_pdf = out_dir / "a.pdf"
    sub_pdf = out_dir / "sub" / "a.pdf"
    assert root_pdf.is_file()
    assert sub_pdf.is_file()
    assert "Root letter alpha" in (PdfReader(root_pdf).pages[0].extract_text() or "")
    assert "Nested letter beta" in (PdfReader(sub_pdf).pages[0].extract_text() or "")


def test_custom_template_preserves_images_in_both_without_duplicate_zip_entries(tmp_path: Path):
    import base64
    import warnings
    import zipfile

    png_a = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
    )
    png_b = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
    )
    img_a = tmp_path / "a.png"
    img_b = tmp_path / "b.png"
    img_a.write_bytes(png_a)
    img_b.write_bytes(png_b)

    tpl_path = tmp_path / "tpl.docx"
    tpl = Document()
    tpl.sections[0].header.paragraphs[0].add_run().add_picture(str(img_a))
    tpl.save(tpl_path)

    src_path = tmp_path / "in.docx"
    src = Document()
    src.add_paragraph("Letter with stamp")
    src.add_paragraph().add_run().add_picture(str(img_b))
    src.save(src_path)

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        res = render_document(
            src_path,
            output_dir=tmp_path / "out",
            output_format="docx",
            template_docx=tpl_path,
        )

    dup_warnings = [w for w in caught if "Duplicate name" in str(w.message)]
    assert not dup_warnings
    with zipfile.ZipFile(res.docx_path) as zf:
        names = zf.namelist()
        assert len(names) == len(set(names))
        media_blobs = {zf.read(n) for n in names if n.startswith("word/media/")}
        assert png_a in media_blobs
        assert png_b in media_blobs


def test_custom_template_strips_inline_sectpr_and_copies_list_numbering(tmp_path: Path):
    import zipfile

    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tpl_path = tmp_path / "tpl.docx"
    tpl = Document()
    tpl.sections[0].header.paragraphs[0].text = "KEEP TEMPLATE HEADER"
    tpl.save(tpl_path)

    src_path = tmp_path / "multi_list.docx"
    src = Document()
    p1 = src.add_paragraph("Bullet item 1", style="List Bullet")
    # Also attach direct w:numPr to verify numbering XML transfer
    pPr = p1._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    numId = OxmlElement("w:numId")
    numId.set(qn("w:val"), "1")
    numPr.append(ilvl)
    numPr.append(numId)
    pPr.append(numPr)
    src.add_section()
    src.add_paragraph("Second section text")
    src.save(src_path)

    res = render_document(
        src_path,
        output_dir=tmp_path / "out",
        output_format="docx",
        template_docx=tpl_path,
    )
    out_doc = Document(res.docx_path)
    # No inline paragraph sectPr should clobber template headers
    for p in out_doc.paragraphs:
        assert p._p.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is None
    assert "KEEP TEMPLATE HEADER" in out_doc.sections[0].header.paragraphs[0].text
    with zipfile.ZipFile(res.docx_path) as zf:
        assert "word/numbering.xml" in zf.namelist()
        assert 'w:numId="' in zf.read("word/numbering.xml").decode("utf-8")


def test_render_document_rejects_path_traversal_output_name(tmp_path: Path):
    sample = _make_letter_docx(tmp_path / "sample.docx")
    for bad_name in ("../escape", "sub/name", "/tmp/evil", "..", "."):
        with pytest.raises(ValueError, match="output_name|Output name"):
            render_document(
                sample,
                output_dir=tmp_path / "out",
                output_name=bad_name,
                output_format="docx",
            )


def test_render_batch_recursive_excludes_own_output_dir_and_handles_external_symlinks(tmp_path: Path):
    in_dir = tmp_path / "in_docs"
    _make_letter_docx(in_dir / "one.docx", body="First letter")
    ext_file = _make_letter_docx(tmp_path / "external.docx", body="Symlinked letter")
    (in_dir / "linked.docx").symlink_to(ext_file)

    # First run with default output dir (in_dir / "output")
    res1 = render_batch(in_dir, recursive=True, output_format="docx")
    assert len(res1.succeeded) == 2
    assert not res1.failed
    assert (in_dir / "output" / "one.docx").is_file()
    assert (in_dir / "output" / "linked.docx").is_file()

    # Second run must NOT pick up in_dir/output/*.docx
    res2 = render_batch(in_dir, recursive=True, output_format="docx")
    assert len(res2.succeeded) == 2
    assert not (in_dir / "output" / "output").exists()

