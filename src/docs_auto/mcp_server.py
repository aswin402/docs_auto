from __future__ import annotations

from pathlib import Path
from typing import Any, Literal

from mcp.server.mcpserver import MCPServer

from docs_auto.config import LayoutConfig, MarginsMm
from docs_auto.pipeline import OutputFormat, render_batch, render_document

mcp = MCPServer("docs-auto")


def _config_from_params(
    mode: Literal["letter", "preserve"],
    margins_mm: dict[str, float] | None,
) -> LayoutConfig:
    if mode not in ("letter", "preserve"):
        raise ValueError(f"Unsupported mode {mode!r}; choose 'letter' or 'preserve'.")
    defaults = MarginsMm()
    if margins_mm:
        margins = MarginsMm(
            top=float(margins_mm.get("top", defaults.top)),
            bottom=float(margins_mm.get("bottom", defaults.bottom)),
            left=float(margins_mm.get("left", defaults.left)),
            right=float(margins_mm.get("right", defaults.right)),
        )
        return LayoutConfig(margins=margins, mode=mode, margins_explicit=True)
    return LayoutConfig(margins=defaults, mode=mode, margins_explicit=False)


@mcp.tool()
def generate_letterhead_doc(
    input_docx: str,
    output_dir: str | None = None,
    output_name: str | None = None,
    format: OutputFormat = "both",
    mode: Literal["letter", "preserve"] = "letter",
    letterhead_pdf: str | None = None,
    template_docx: str | None = None,
    margins_mm: dict[str, float] | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    """Place a single DOCX onto the company letterhead and emit editable DOCX and/or PDF."""
    cfg = _config_from_params(mode, margins_mm)
    res = render_document(
        input_docx=Path(input_docx),
        output_dir=Path(output_dir) if output_dir else None,
        output_name=output_name,
        output_format=format,
        config=cfg,
        letterhead_pdf=Path(letterhead_pdf) if letterhead_pdf else None,
        template_docx=Path(template_docx) if template_docx else None,
        overwrite=overwrite,
    )
    return {
        "input_docx": str(res.input_docx),
        "docx_path": str(res.docx_path) if res.docx_path else None,
        "pdf_path": str(res.pdf_path) if res.pdf_path else None,
        "pages": res.pages,
        "elapsed_ms": res.elapsed_ms,
    }


@mcp.tool()
def generate_letterhead_batch(
    input_dir: str,
    output_dir: str | None = None,
    recursive: bool = False,
    format: OutputFormat = "both",
    mode: Literal["letter", "preserve"] = "letter",
    letterhead_pdf: str | None = None,
    template_docx: str | None = None,
    margins_mm: dict[str, float] | None = None,
) -> dict[str, Any]:
    """Batch-render all DOCX files in input_dir onto the company letterhead."""
    cfg = _config_from_params(mode, margins_mm)
    batch = render_batch(
        input_dir=Path(input_dir),
        output_dir=Path(output_dir) if output_dir else None,
        recursive=recursive,
        output_format=format,
        config=cfg,
        letterhead_pdf=Path(letterhead_pdf) if letterhead_pdf else None,
        template_docx=Path(template_docx) if template_docx else None,
    )
    return {
        "succeeded": [
            {
                "input_docx": str(item.input_docx),
                "docx_path": str(item.docx_path) if item.docx_path else None,
                "pdf_path": str(item.pdf_path) if item.pdf_path else None,
                "pages": item.pages,
                "elapsed_ms": item.elapsed_ms,
            }
            for item in batch.succeeded
        ],
        "failed": batch.failed,
        "elapsed_ms": batch.elapsed_ms,
    }


def main() -> None:
    """Run the docs-auto MCP server over stdio."""
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
