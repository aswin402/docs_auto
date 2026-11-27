from pathlib import Path
import pytest
from docs_auto.config import (
    LayoutConfig,
    MarginsMm,
    PageSizeMm,
    default_letterhead_path,
    validate_source_choice,
)


def test_default_letterhead_exists():
    path = default_letterhead_path()
    assert path.name == "LetterHead_PLAIN.pdf"
    assert path.is_file()


def test_default_layout_values():
    cfg = LayoutConfig()
    assert cfg.margins == MarginsMm(top=58.0, bottom=42.0, left=21.0, right=21.0)
    assert cfg.font_name == "Lato"
    assert cfg.font_size_pt == 11.0
    assert cfg.text_color_hex == "111111"
    assert cfg.line_spacing == 1.15
    assert cfg.mode == "letter"


def test_page_size_rejects_impossible_margins():
    page = PageSizeMm(width=210.0, height=297.0)
    assert page.printable_width(MarginsMm()) == pytest.approx(168.0)
    with pytest.raises(ValueError, match="margins"):
        page.validate_margins(MarginsMm(left=120.0, right=100.0))
    with pytest.raises(ValueError, match="margins"):
        page.validate_margins(MarginsMm(top=-1.0))


def test_validate_source_choice_mutually_exclusive(tmp_path: Path):
    pdf = tmp_path / "lh.pdf"
    tpl = tmp_path / "tpl.docx"
    pdf.write_bytes(b"%PDF-1.4")
    tpl.write_bytes(b"PK")
    with pytest.raises(ValueError, match="mutually exclusive"):
        validate_source_choice(pdf, tpl)
    lh, tmpl = validate_source_choice(None, None)
    assert lh == default_letterhead_path()
    assert tmpl is None
