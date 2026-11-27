# Changelog

All notable changes to `docs-auto` are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.0.1] - 2026-11-27

### Added
- **Core Pipeline (`docs_auto.pipeline`):** Single-document (`render_document`) and batch-directory (`render_batch`) automation producing editable `.docx` and/or print-ready `.pdf` files with atomic writes and in-place overwrite protection.
- **PDF Letterhead Template Engine (`docs_auto.template`):** Dynamic page geometry reading from PDF `MediaBox`, SHA-256 cached 300 DPI PNG rendering via `pdftoppm`, and schema-valid full-bleed behind-text `wp:anchor` header injection for `.docx` outputs.
- **OOXML-Preserving Normalizer (`docs_auto.normalizer`):**
  - `letter` mode for clean business letter formatting (`Lato` 11 pt, `58 / 42 / 21 / 21 mm` margins, right-aligned `DD-MM-YYYY` date, tight `To,` address block, generous wet-stamp signature gaps, bold signatory and specimen signature headings).
  - `preserve` mode keeping raw alignment, blank lines, and run styling intact inside safe letterhead margins.
  - Preserves inline images, hyperlinks, soft line breaks (`<w:br/>`), and tables while clamping over-wide tables (deduplicating merged cells) and stripping pre-existing headers/footers.
- **Custom `.docx` Template Support (`docs_auto.docx_builder`):** Populates user-provided `.docx` templates while safely cloning media parts (avoiding duplicate ZIP entries), transferring list numbering (`word/numbering.xml`), and stripping inline `<w:sectPr>` overrides.
- **Isolated Batched PDF Renderer (`docs_auto.pdf_builder`):** Concurrency-safe LibreOffice headless conversion (`-env:UserInstallation` per invocation, unique staged filenames) paired with `pypdf` page-by-page vector overlay onto untouched `LetterHead_PLAIN.pdf`.
- **CLI (`docs-auto`) & MCP Server (`docs-auto-mcp`):** Full command-line interface and `MCPServer` stdio server exposing `generate_letterhead_doc` and `generate_letterhead_batch`.
- **Bundled Asset & Test Suite:** Bundled `assets/LetterHead_PLAIN.pdf` and 35 automated pytest tests covering layout normalization, OOXML validity, merged tables, path traversal protection, concurrent LibreOffice execution, batch recursion, CLI, and MCP tools.
