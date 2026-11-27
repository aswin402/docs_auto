# docs-auto

Automated letterhead document generation (`v0.0.1`).  
Takes any `.docx` document (single file or directory batch), normalizes its layout into the letterhead safe zone, and outputs **both** an editable `.docx` (with a locked behind-text header background) and a print-ready `.pdf` with 1:1 pagination, untouched vector PDF letterhead artwork, and selectable embedded text.

---

## Features

- **Dual Output with 1:1 Parity:** Emits both an editable `.docx` and a print-ready `.pdf` from a single pipeline so line wraps and page breaks match identically.
- **Untouched Vector PDF Letterhead:** Composites LibreOffice-rendered content pages directly onto your PDF letterhead via `pypdf` instead of lossy PDF-to-DOCX conversion.
- **Locked Behind-Text `.docx` Header:** Renders and caches a 300 DPI letterhead PNG (keyed by SHA-256) and embeds it as a full-bleed behind-text `wp:anchor` header image that repeats cleanly across multi-page documents without shifting during edits.
- **OOXML-Preserving Transforms:** Clones and transforms `.docx` XML in place, preserving inline images, hyperlinks, lists, line breaks (`<w:br/>`), and tables (clamping over-wide tables to the printable width while respecting merged cells).
- **Two Formatting Modes:**
  - `letter` *(default)*: Normalizes raw business letters (`Lato` 11 pt, right-aligned `DD-MM-YYYY` date, tight `To,` recipient block, clean signature/wet-stamp spacing, bold signatory & specimen signature headers).
  - `preserve`: Keeps raw alignment, blank lines, and run styling intact while enforcing safe letterhead margins and table clamping.
- **Custom Templates & Letterheads:** Supports custom PDF letterheads (`--letterhead`, reading page dimensions dynamically from `MediaBox` + optional margin overrides) or custom `.docx` templates (`--template`).
- **Fast & Concurrency-Safe:** ~0.9s per document; batch runs process all files in a single isolated LibreOffice invocation (`-env:UserInstallation`) and write outputs atomically.
- **CLI + MCP Server:** Use directly from the terminal/scripts (`docs-auto`) or expose to AI assistants over stdio (`docs-auto-mcp`).

---

## Pipeline Overview

```text
Input .docx
   │
   ▼
OOXML Normalizer (safe margins, Lato typography, table clamping, letter/preserve rules)
   ├──► Editable .docx   (cached 300 DPI behind-text wp:anchor header)
   └──► Content-only .docx ──► Isolated soffice --headless ──► pypdf overlay on LetterHead_PLAIN.pdf ──► Final .pdf
```

---

## Requirements

- **Python:** 3.12+ managed with [`uv`](https://docs.astral.sh/uv/)
- **System tools:** `libreoffice` (`soffice`), `pdftoppm` (`poppler-utils`)
- **System font:** `Lato` (Regular, Bold, BoldItalic)

---

## Installation

```bash
git clone https://github.com/aswin402/docs_auto.git
cd docs_auto
uv sync
```

Place your default company letterhead PDF at `assets/LetterHead_PLAIN.pdf` (gitignored), or pass `--letterhead /path/to/letterhead.pdf` at runtime.

---

## CLI Usage (`docs-auto`)

### Single Document

By default, outputs are written to `<input_dir>/output/` (preventing accidental in-place overwrite of the source `.docx`):

```bash
uv run docs-auto /path/to/Authorisation_Letter.docx -o ./output --name "Authorisation Letter"
```

### Batch Directory

Converts all `*.docx` files in a directory (skipping Word temporary `~$*.docx` lock files) using a single batched LibreOffice process:

```bash
uv run docs-auto ./letters_in/ -o ./letters_out/ --recursive
```

### Additional Examples

```bash
# Generate PDF only
uv run docs-auto input.docx -o ./output --format pdf

# Preserve original fonts/alignment/spacing inside safe letterhead margins
uv run docs-auto notice.docx -o ./output --mode preserve

# Use a custom PDF letterhead with custom margins (mm)
uv run docs-auto input.docx --letterhead ./brand.pdf --margin-top 50 --margin-bottom 40

# Populate a custom .docx letterhead template directly
uv run docs-auto input.docx --template ./custom_letterhead.docx -o ./output
```

### CLI Options

| Flag | Default | Description |
| --- | --- | --- |
| `input` | *(required)* | Input `.docx` file or directory |
| `-o, --output-dir` | `<input_dir>/output` | Target output directory |
| `--name` | Input filename stem | Custom output stem (single-file mode only) |
| `--format` | `both` | Output format: `both`, `pdf`, or `docx` |
| `--mode` | `letter` | Formatting mode: `letter` or `preserve` |
| `--letterhead` | `assets/LetterHead_PLAIN.pdf` | Path to PDF letterhead (mutually exclusive with `--template`) |
| `--template` | `None` | Path to custom `.docx` template (mutually exclusive with `--letterhead`) |
| `--margin-top/bottom/left/right` | `58 / 42 / 21 / 21` mm | Override page margins in millimeters |
| `--recursive` | `false` | Scan subdirectories recursively in batch mode |
| `--overwrite` | `false` | Allow overwriting the input `.docx` in place |

---

## MCP Server (`docs-auto-mcp`)

The package includes an MCP stdio server built on `mcp.server.mcpserver.MCPServer` exposing the same core pipeline.

### Client Configuration

```json
{
  "mcpServers": {
    "docs-auto": {
      "command": "uv",
      "args": [
        "--directory",
        "/home/user/projects/automations/docs_auto",
        "run",
        "docs-auto-mcp"
      ]
    }
  }
}
```

### Exposed Tools

- **`generate_letterhead_doc`** — Formats a single `.docx` onto letterhead and returns `{input_docx, docx_path, pdf_path, pages, elapsed_ms}`.
- **`generate_letterhead_batch`** — Batch-renders a folder of `.docx` files and returns `{succeeded, failed, elapsed_ms}`.

---

## Python API

```python
from pathlib import Path
from docs_auto.config import LayoutConfig
from docs_auto.pipeline import render_document

result = render_document(
    input_docx=Path("Authorisation_Letter.docx"),
    output_dir=Path("output"),
    output_name="Authorisation Letter",
    output_format="both",
    config=LayoutConfig(mode="letter"),
)
print(result.docx_path, result.pdf_path, result.pages)
```

---

## Project Structure

```text
docs_auto/
├── assets/
│   └── LetterHead_PLAIN.pdf   # Local default A4 letterhead PDF (gitignored)
├── src/docs_auto/
│   ├── config.py              # LayoutConfig, margin validation, defaults
│   ├── template.py            # PDF MediaBox geometry, cached PNG, behind-text header XML
│   ├── normalizer.py          # OOXML-preserving letter & preserve normalizer
│   ├── docx_builder.py        # Letterhead .docx and custom template builder
│   ├── pdf_builder.py         # Isolated batched LibreOffice + pypdf vector overlay
│   ├── pipeline.py            # Public render_document() and render_batch() API
│   ├── cli.py                 # docs-auto CLI entrypoint
│   └── mcp_server.py          # docs-auto-mcp stdio server
├── tests/                     # Automated pytest suite
├── CHANGELOG.md
└── pyproject.toml
```

---

## Development & Testing

```bash
uv run pytest -v
```

See [CHANGELOG.md](CHANGELOG.md) for release history.
