from __future__ import annotations

import pytest
from pypdf import PdfWriter

import docs_auto.config as config_mod


@pytest.fixture(scope="session", autouse=True)
def _fallback_letterhead_when_asset_absent(tmp_path_factory: pytest.TempPathFactory):
    """Provide a synthetic A4 PDF letterhead when local gitignored asset is absent."""
    if config_mod.default_letterhead_path().is_file():
        yield
        return

    fake_root = tmp_path_factory.mktemp("synthetic_repo")
    assets_dir = fake_root / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = assets_dir / config_mod.DEFAULT_LETTERHEAD_FILENAME
    writer = PdfWriter()
    writer.add_blank_page(width=595.2, height=841.92)
    with pdf_path.open("wb") as fh:
        writer.write(fh)

    orig_root = config_mod.REPO_ROOT
    config_mod.REPO_ROOT = fake_root
    try:
        yield
    finally:
        config_mod.REPO_ROOT = orig_root
