from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_LETTERHEAD_FILENAME = "LetterHead_PLAIN.pdf"


@dataclass(frozen=True)
class MarginsMm:
    """Page margins in millimeters."""

    top: float = 58.0
    bottom: float = 42.0
    left: float = 21.0
    right: float = 21.0


@dataclass(frozen=True)
class PageSizeMm:
    """Page dimensions in millimeters."""

    width: float
    height: float

    def printable_width(self, margins: MarginsMm) -> float:
        self.validate_margins(margins)
        return self.width - margins.left - margins.right

    def printable_height(self, margins: MarginsMm) -> float:
        self.validate_margins(margins)
        return self.height - margins.top - margins.bottom

    def validate_margins(self, margins: MarginsMm) -> None:
        if min(margins.top, margins.bottom, margins.left, margins.right) < 0:
            raise ValueError("Page margins must be non-negative.")
        if margins.left + margins.right >= self.width:
            raise ValueError(
                f"Horizontal margins ({margins.left + margins.right:.1f} mm) "
                f"exceed page width ({self.width:.1f} mm)."
            )
        if margins.top + margins.bottom >= self.height:
            raise ValueError(
                f"Vertical margins ({margins.top + margins.bottom:.1f} mm) "
                f"exceed page height ({self.height:.1f} mm)."
            )


@dataclass(frozen=True)
class LayoutConfig:
    """Layout and typography settings for letterhead rendering."""

    margins: MarginsMm = field(default_factory=MarginsMm)
    font_name: str = "Lato"
    font_size_pt: float = 11.0
    text_color_hex: str = "111111"
    line_spacing: float = 1.15
    mode: Literal["letter", "preserve"] = "letter"
    margins_explicit: bool = False


def default_letterhead_path() -> Path:
    """Return the default local PDF letterhead path under assets/."""
    return REPO_ROOT / "assets" / DEFAULT_LETTERHEAD_FILENAME


def validate_source_choice(
    letterhead_pdf: Path | None,
    template_docx: Path | None,
) -> tuple[Path | None, Path | None]:
    """Validate mutually exclusive letterhead PDF vs custom DOCX template choice."""
    if letterhead_pdf is not None and template_docx is not None:
        raise ValueError("--letterhead and --template are mutually exclusive.")
    if template_docx is not None:
        resolved_tpl = Path(template_docx).expanduser().resolve()
        if not resolved_tpl.is_file():
            raise FileNotFoundError(f"Template DOCX not found: {resolved_tpl}")
        return None, resolved_tpl
    resolved_lh = (
        Path(letterhead_pdf).expanduser().resolve()
        if letterhead_pdf is not None
        else default_letterhead_path()
    )
    if not resolved_lh.is_file():
        raise FileNotFoundError(f"Letterhead PDF not found: {resolved_lh}")
    return resolved_lh, None
