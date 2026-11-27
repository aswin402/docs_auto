from __future__ import annotations

import argparse
import sys
from pathlib import Path

from docs_auto.config import LayoutConfig, MarginsMm
from docs_auto.pipeline import render_batch, render_document


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docs-auto",
        description=(
            "Format input DOCX file(s) onto a PDF letterhead (or custom DOCX template) "
            "and emit editable DOCX and/or print-ready PDF outputs."
        ),
    )
    parser.add_argument(
        "input",
        type=Path,
        help="Input .docx file or directory containing .docx files.",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=None,
        help="Output directory (default: <input_dir>/output).",
    )
    parser.add_argument(
        "--name",
        type=str,
        default=None,
        help="Output filename stem for single-file mode (without extension).",
    )
    parser.add_argument(
        "--format",
        choices=("both", "pdf", "docx"),
        default="both",
        help="Output formats to generate (default: both).",
    )
    parser.add_argument(
        "--mode",
        choices=("letter", "preserve"),
        default="letter",
        help="Formatting mode: 'letter' (clean business letter style) or 'preserve' (keep raw layout).",
    )
    parser.add_argument(
        "--letterhead",
        type=Path,
        default=None,
        help="Path to PDF letterhead (default: assets/LetterHead_PLAIN.pdf).",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=None,
        help="Path to custom DOCX letterhead template (mutually exclusive with --letterhead).",
    )
    parser.add_argument("--margin-top", type=float, default=None, help="Top margin in mm.")
    parser.add_argument("--margin-bottom", type=float, default=None, help="Bottom margin in mm.")
    parser.add_argument("--margin-left", type=float, default=None, help="Left margin in mm.")
    parser.add_argument("--margin-right", type=float, default=None, help="Right margin in mm.")
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Scan subdirectories recursively when input is a folder.",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Allow overwriting the input DOCX in place (single-file mode only).",
    )
    return parser


def _build_layout_config(args: argparse.Namespace) -> LayoutConfig:
    defaults = MarginsMm()
    margins_explicit = any(
        val is not None
        for val in (args.margin_top, args.margin_bottom, args.margin_left, args.margin_right)
    )
    margins = MarginsMm(
        top=args.margin_top if args.margin_top is not None else defaults.top,
        bottom=args.margin_bottom if args.margin_bottom is not None else defaults.bottom,
        left=args.margin_left if args.margin_left is not None else defaults.left,
        right=args.margin_right if args.margin_right is not None else defaults.right,
    )
    return LayoutConfig(
        margins=margins,
        mode=args.mode,
        margins_explicit=margins_explicit,
    )


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    input_path: Path = args.input.expanduser()
    cfg = _build_layout_config(args)

    try:
        if input_path.is_dir():
            if args.name:
                raise ValueError("--name cannot be used when input is a directory.")
            batch = render_batch(
                input_dir=input_path,
                output_dir=args.output_dir,
                recursive=args.recursive,
                output_format=args.format,
                config=cfg,
                letterhead_pdf=args.letterhead,
                template_docx=args.template,
            )
            for item in batch.succeeded:
                parts = [str(p) for p in (item.docx_path, item.pdf_path) if p is not None]
                print(f"OK ({item.elapsed_ms} ms): " + " | ".join(parts))
            for err in batch.failed:
                print(
                    f"FAIL: {err['input_docx']} -> {err['error']}",
                    file=sys.stderr,
                )
            print(
                f"Done: {len(batch.succeeded)} succeeded, {len(batch.failed)} failed ({batch.elapsed_ms} ms)."
            )
            return 0 if not batch.failed else 1

        if not input_path.is_file():
            raise FileNotFoundError(f"Input path not found: {input_path}")

        res = render_document(
            input_docx=input_path,
            output_dir=args.output_dir,
            output_name=args.name,
            output_format=args.format,
            config=cfg,
            letterhead_pdf=args.letterhead,
            template_docx=args.template,
            overwrite=args.overwrite,
        )
        if res.docx_path is not None:
            print(f"DOCX: {res.docx_path}")
        if res.pdf_path is not None:
            print(f"PDF:  {res.pdf_path} ({res.pages} page(s))")
        print(f"Done in {res.elapsed_ms} ms.")
        return 0
    except (ValueError, FileNotFoundError, NotADirectoryError, RuntimeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
