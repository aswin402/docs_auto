from __future__ import annotations

from pathlib import Path

from docx import Document

from docs_auto.cli import main


def _make_sample(path: Path, body: str = "CLI test body.") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.add_paragraph("Date: 26.11.2026")
    doc.add_paragraph("To,")
    doc.add_paragraph("Recipient Dept, Chennai.")
    doc.add_paragraph(body)
    doc.save(path)
    return path


def test_cli_single_file_and_name_override(tmp_path: Path, capsys):
    sample = _make_sample(tmp_path / "raw_input.docx")
    out_dir = tmp_path / "out"

    code = main([str(sample), "-o", str(out_dir), "--name", "Authorisation Letter"])
    assert code == 0
    assert (out_dir / "Authorisation Letter.docx").is_file()
    assert (out_dir / "Authorisation Letter.pdf").is_file()
    captured = capsys.readouterr()
    assert "Authorisation Letter.pdf" in captured.out


def test_cli_batch_directory(tmp_path: Path):
    in_dir = tmp_path / "docs"
    _make_sample(in_dir / "one.docx", "Batch one")
    _make_sample(in_dir / "two.docx", "Batch two")
    out_dir = tmp_path / "batch_out"

    code = main([str(in_dir), "-o", str(out_dir), "--format", "pdf"])
    assert code == 0
    assert (out_dir / "one.pdf").is_file()
    assert (out_dir / "two.pdf").is_file()
    assert not (out_dir / "one.docx").exists()


def test_cli_rejects_both_letterhead_and_template(tmp_path: Path, capsys):
    sample = _make_sample(tmp_path / "in.docx")
    lh = tmp_path / "lh.pdf"
    tpl = tmp_path / "tpl.docx"
    lh.write_bytes(b"%PDF-1.4")
    Document().save(tpl)

    code = main([str(sample), "--letterhead", str(lh), "--template", str(tpl)])
    assert code != 0
    captured = capsys.readouterr()
    assert "mutually exclusive" in captured.err.lower()
