from __future__ import annotations

import io
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from pypdf.errors import PyPdfError


def convert_docx_batch_to_pdf(
    docx_paths: list[Path],
    out_dir: Path,
    timeout_s: int = 120,
) -> list[Path]:
    """Convert one or more DOCX files to PDF in a single isolated LibreOffice call."""
    if not docx_paths:
        return []

    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="docs_auto_lo_") as tmp_root_str:
        tmp_root = Path(tmp_root_str)
        profile_dir = tmp_root / "profile"
        staged_dir = tmp_root / "staged"
        profile_dir.mkdir(parents=True, exist_ok=True)
        staged_dir.mkdir(parents=True, exist_ok=True)

        staged_files: list[Path] = []
        expected_pdfs: list[Path] = []
        for idx, src in enumerate(docx_paths):
            src_path = Path(src)
            if not src_path.is_file():
                raise FileNotFoundError(f"DOCX not found for PDF conversion: {src_path}")
            staged_name = f"{idx:04d}_{src_path.stem}.docx"
            staged_path = staged_dir / staged_name
            shutil.copy2(src_path, staged_path)
            staged_files.append(staged_path)
            expected_pdfs.append(out_dir / f"{staged_path.stem}.pdf")

        cmd = [
            "soffice",
            "--headless",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_dir),
            *(str(p) for p in staged_files),
        ]
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=timeout_s,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(
                f"LibreOffice PDF conversion timed out after {timeout_s}s."
            ) from exc

        if proc.returncode != 0:
            details = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(
                f"LibreOffice PDF conversion failed (exit {proc.returncode}): {details}"
            )

        missing = [p for p in expected_pdfs if not p.is_file()]
        if missing:
            raise RuntimeError(
                f"LibreOffice did not produce expected PDF(s): {', '.join(str(m) for m in missing)}"
            )
        return expected_pdfs


def overlay_pdf_on_letterhead(
    content_pdf: Path,
    letterhead_pdf: Path,
    output_pdf: Path,
) -> int:
    """Stamp every page of content_pdf onto letterhead_pdf page 0 and write atomically."""
    content_pdf = Path(content_pdf)
    letterhead_pdf = Path(letterhead_pdf)
    output_pdf = Path(output_pdf)

    try:
        content_reader = PdfReader(str(content_pdf))
        if content_reader.is_encrypted:
            raise ValueError(f"Invalid PDF file (encrypted): {content_pdf}")
    except PyPdfError as exc:
        raise ValueError(f"Invalid PDF file: {content_pdf}") from exc

    letterhead_bytes = letterhead_pdf.read_bytes()
    try:
        lh_check = PdfReader(io.BytesIO(letterhead_bytes))
        if lh_check.is_encrypted:
            raise ValueError(f"Invalid PDF file (encrypted): {letterhead_pdf}")
        if not lh_check.pages:
            raise ValueError(f"Invalid PDF file (no pages): {letterhead_pdf}")
    except PyPdfError as exc:
        raise ValueError(f"Invalid PDF file: {letterhead_pdf}") from exc

    writer = PdfWriter()
    for content_page in content_reader.pages:
        # Attach a fresh letterhead page to writer first (required by pypdf 7+)
        base_page = writer.add_page(PdfReader(io.BytesIO(letterhead_bytes)).pages[0])
        base_page.merge_page(content_page)

    output_pdf.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        dir=str(output_pdf.parent),
        prefix=".docs_auto_",
        suffix=".pdf",
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as f:
            writer.write(f)
        os.replace(tmp_path, output_pdf)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise

    return len(content_reader.pages)
