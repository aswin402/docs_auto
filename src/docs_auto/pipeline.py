from __future__ import annotations

import os
import shutil
import tempfile
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

from pypdf import PdfReader

from docs_auto.config import LayoutConfig, validate_source_choice
from docs_auto.docx_builder import build_from_docx_template, build_pdf_letterhead_docs
from docs_auto.pdf_builder import convert_docx_batch_to_pdf, overlay_pdf_on_letterhead

OutputFormat = Literal["both", "docx", "pdf"]


@dataclass(frozen=True)
class RenderResult:
    """Result for a single rendered input DOCX."""

    input_docx: Path
    docx_path: Path | None
    pdf_path: Path | None
    pages: int | None
    elapsed_ms: int


@dataclass(frozen=True)
class BatchResult:
    """Aggregated result for a batch directory render."""

    succeeded: list[RenderResult]
    failed: list[dict[str, str]]
    elapsed_ms: int


def _validate_format(output_format: str) -> OutputFormat:
    if output_format not in ("both", "docx", "pdf"):
        raise ValueError(
            f"Unsupported output format {output_format!r}; choose 'both', 'docx', or 'pdf'."
        )
    return output_format  # type: ignore[return-value]


def _move_pdf_atomic(src_pdf: Path, dst_pdf: Path) -> int:
    dst_pdf.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        dir=str(dst_pdf.parent),
        prefix=".docs_auto_",
        suffix=".pdf",
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(src_pdf, tmp_path)
        pages = len(PdfReader(str(tmp_path)).pages)
        os.replace(tmp_path, dst_pdf)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise
    return pages


def _validate_output_name(name: str) -> str:
    stem = name.strip()
    if (
        not stem
        or stem in (".", "..")
        or "/" in stem
        or "\\" in stem
        or "\x00" in stem
        or Path(stem).name != stem
    ):
        raise ValueError(
            f"Invalid output_name {name!r}: must be a plain filename stem without path separators."
        )
    return stem


def render_document(
    input_docx: Path,
    output_dir: Path | None = None,
    output_name: str | None = None,
    output_format: OutputFormat = "both",
    config: LayoutConfig | None = None,
    letterhead_pdf: Path | None = None,
    template_docx: Path | None = None,
    overwrite: bool = False,
) -> RenderResult:
    """Render a single input DOCX onto letterhead, emitting DOCX and/or PDF."""
    t0 = time.perf_counter()
    fmt = _validate_format(output_format)
    cfg = config or LayoutConfig()
    src = Path(input_docx).expanduser().resolve()
    if not src.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {src}")

    resolved_lh, resolved_tpl = validate_source_choice(letterhead_pdf, template_docx)

    out_dir = (
        Path(output_dir).expanduser().resolve()
        if output_dir is not None
        else (src.parent / "output").resolve()
    )
    stem = _validate_output_name(output_name if output_name is not None else src.stem)

    want_docx = fmt in ("both", "docx")
    want_pdf = fmt in ("both", "pdf")

    docx_target = (out_dir / f"{stem}.docx").resolve() if want_docx else None
    pdf_target = (out_dir / f"{stem}.pdf").resolve() if want_pdf else None
    if (docx_target is not None and docx_target.parent != out_dir) or (
        pdf_target is not None and pdf_target.parent != out_dir
    ):
        raise ValueError(f"Output path escapes target output directory: {out_dir}")

    if docx_target is not None and docx_target == src and not overwrite:
        raise ValueError(
            f"Refusing to overwrite input DOCX in place ({src}); "
            "specify another --output-dir or pass --overwrite."
        )

    out_dir.mkdir(parents=True, exist_ok=True)
    pages: int | None = None

    with tempfile.TemporaryDirectory(prefix="docs_auto_work_") as work_str:
        work_dir = Path(work_str)
        if resolved_tpl is not None:
            populated_docx = docx_target if docx_target is not None else work_dir / f"{stem}.docx"
            build_from_docx_template(src, populated_docx, resolved_tpl, cfg)
            if pdf_target is not None:
                raw_pdfs = convert_docx_batch_to_pdf([populated_docx], work_dir / "raw_pdf")
                pages = _move_pdf_atomic(raw_pdfs[0], pdf_target)
        else:
            assert resolved_lh is not None
            content_docx = work_dir / f"{stem}_content.docx"
            build_pdf_letterhead_docs(
                input_docx=src,
                content_docx=content_docx,
                letterhead_docx=docx_target,
                letterhead_pdf=resolved_lh,
                config=cfg,
            )
            if pdf_target is not None:
                raw_pdfs = convert_docx_batch_to_pdf([content_docx], work_dir / "raw_pdf")
                pages = overlay_pdf_on_letterhead(raw_pdfs[0], resolved_lh, pdf_target)

    elapsed_ms = int((time.perf_counter() - t0) * 1000)
    return RenderResult(
        input_docx=src,
        docx_path=docx_target,
        pdf_path=pdf_target,
        pages=pages,
        elapsed_ms=elapsed_ms,
    )


def render_batch(
    input_dir: Path,
    output_dir: Path | None = None,
    recursive: bool = False,
    output_format: OutputFormat = "both",
    config: LayoutConfig | None = None,
    letterhead_pdf: Path | None = None,
    template_docx: Path | None = None,
) -> BatchResult:
    """Batch-render all DOCX files in input_dir using a single batched LibreOffice call."""
    t0 = time.perf_counter()
    fmt = _validate_format(output_format)
    cfg = config or LayoutConfig()
    src_dir = Path(input_dir).expanduser().resolve()
    if not src_dir.is_dir():
        raise NotADirectoryError(f"Input directory not found: {src_dir}")

    resolved_lh, resolved_tpl = validate_source_choice(letterhead_pdf, template_docx)
    out_root = (
        Path(output_dir).expanduser().resolve()
        if output_dir is not None
        else (src_dir / "output").resolve()
    )

    pattern_iter = src_dir.rglob("*.docx") if recursive else src_dir.glob("*.docx")
    out_inside_src = out_root != src_dir and out_root.is_relative_to(src_dir)
    input_entries: list[tuple[Path, Path]] = []
    for p in sorted(pattern_iter):
        if not p.is_file() or p.name.startswith("~$"):
            continue
        if out_inside_src and (p.is_relative_to(out_root) or p.resolve().is_relative_to(out_root)):
            continue
        rel = p.relative_to(src_dir)
        input_entries.append((p.resolve(), rel))

    want_docx = fmt in ("both", "docx")
    want_pdf = fmt in ("both", "pdf")

    succeeded: list[RenderResult] = []
    failed: list[dict[str, str]] = []

    with tempfile.TemporaryDirectory(prefix="docs_auto_batch_") as work_str:
        work_dir = Path(work_str)
        staged_items: list[tuple[Path, Path | None, Path | None, Path, float]] = []

        for idx, (src, rel) in enumerate(input_entries):
            item_t0 = time.perf_counter()
            item_out_dir = (out_root / rel.parent).resolve()
            item_out_dir.mkdir(parents=True, exist_ok=True)

            stem = rel.stem
            docx_target = (item_out_dir / f"{stem}.docx").resolve() if want_docx else None
            pdf_target = (item_out_dir / f"{stem}.pdf").resolve() if want_pdf else None

            if docx_target is not None and docx_target == src:
                failed.append(
                    {
                        "input_docx": str(src),
                        "error": "Output DOCX would overwrite input DOCX; choose a separate output_dir.",
                    }
                )
                continue

            try:
                if resolved_tpl is not None:
                    populated = (
                        docx_target
                        if docx_target is not None
                        else work_dir / f"{idx:04d}_{src.stem}.docx"
                    )
                    build_from_docx_template(src, populated, resolved_tpl, cfg)
                    pdf_source_docx = populated
                else:
                    assert resolved_lh is not None
                    content_docx = work_dir / f"{idx:04d}_{src.stem}_content.docx"
                    build_pdf_letterhead_docs(
                        input_docx=src,
                        content_docx=content_docx,
                        letterhead_docx=docx_target,
                        letterhead_pdf=resolved_lh,
                        config=cfg,
                    )
                    pdf_source_docx = content_docx
                staged_items.append((src, docx_target, pdf_target, pdf_source_docx, item_t0))
            except Exception as exc:
                failed.append({"input_docx": str(src), "error": str(exc)})

        if want_pdf and staged_items:
            raw_pdfs = convert_docx_batch_to_pdf(
                [item[3] for item in staged_items],
                work_dir / "raw_pdf",
            )
            for (src, docx_target, pdf_target, _staged, item_t0), raw_pdf in zip(
                staged_items, raw_pdfs, strict=True
            ):
                assert pdf_target is not None
                try:
                    if resolved_tpl is not None:
                        pages = _move_pdf_atomic(raw_pdf, pdf_target)
                    else:
                        assert resolved_lh is not None
                        pages = overlay_pdf_on_letterhead(raw_pdf, resolved_lh, pdf_target)
                    succeeded.append(
                        RenderResult(
                            input_docx=src,
                            docx_path=docx_target,
                            pdf_path=pdf_target,
                            pages=pages,
                            elapsed_ms=int((time.perf_counter() - item_t0) * 1000),
                        )
                    )
                except Exception as exc:
                    failed.append({"input_docx": str(src), "error": str(exc)})
        else:
            for src, docx_target, _pdf_target, _staged, item_t0 in staged_items:
                succeeded.append(
                    RenderResult(
                        input_docx=src,
                        docx_path=docx_target,
                        pdf_path=None,
                        pages=None,
                        elapsed_ms=int((time.perf_counter() - item_t0) * 1000),
                    )
                )

    return BatchResult(
        succeeded=succeeded,
        failed=failed,
        elapsed_ms=int((time.perf_counter() - t0) * 1000),
    )
