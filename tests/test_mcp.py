from __future__ import annotations

import asyncio
from pathlib import Path

from docx import Document

from docs_auto.mcp_server import (
    generate_letterhead_batch,
    generate_letterhead_doc,
    mcp,
)


def _make_sample(path: Path, body: str = "MCP test body.") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.add_paragraph("Date: 26.11.2026")
    doc.add_paragraph("To,")
    doc.add_paragraph("Recipient Dept, Chennai.")
    doc.add_paragraph(body)
    doc.save(path)
    return path


def test_mcp_generate_letterhead_doc_returns_structured_dict(tmp_path: Path):
    sample = _make_sample(tmp_path / "in.docx")
    out_dir = tmp_path / "out"

    res = generate_letterhead_doc(
        str(sample),
        output_dir=str(out_dir),
        output_name="Auth",
    )
    assert Path(res["docx_path"]).is_file()
    assert Path(res["pdf_path"]).is_file()
    assert res["pages"] == 1
    assert res["elapsed_ms"] >= 0


def test_mcp_generate_letterhead_batch_returns_succeeded_and_failed(tmp_path: Path):
    in_dir = tmp_path / "in"
    _make_sample(in_dir / "good.docx", "Good letter")
    (in_dir / "bad.docx").write_bytes(b"not a docx")
    out_dir = tmp_path / "out"

    res = generate_letterhead_batch(str(in_dir), output_dir=str(out_dir))
    assert len(res["succeeded"]) == 1
    assert len(res["failed"]) == 1
    assert "bad.docx" in res["failed"][0]["input_docx"]


def test_mcp_server_registers_both_tools():
    tools = asyncio.run(mcp.list_tools())
    names = {t.name for t in tools}
    assert names == {"generate_letterhead_doc", "generate_letterhead_batch"}
