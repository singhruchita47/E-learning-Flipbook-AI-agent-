"""Brand theme model for the AISECT Learn Flip-Book Studio.

A theme is just two user-facing colors (Primary + Secondary). In the original
AISECT Classic design Primary = Orange (#E36C0A) and Secondary = Blue (#124395).
All tints are derived automatically so every preset / custom pair stays coherent.
The default theme reproduces the original hard-coded colors exactly.

Where each colour is used (single source of truth - doc_builder.py, the live PDF re-skin in viewer.py
and the tests all rely on this table):

  PRIMARY   (#E36C0A in Classic)  cover hero banner + chapter-separator background, running header/footer bars,
                                  H1 "1.1" headings, learning-objectives box, completion banner fill,
                                  table accents, infographic numerals
  SECONDARY (#124395 in Classic)  cover decorative wave / accent borders, header bottom line, H2 "1.1.1" headings,
                                  table header row, TOC heading, completion banner border, box borders
  SOFT_*    derived tints of the two above (backgrounds of boxes, alternating table rows)
  PRIMARY_DARK  derived shade of primary (second shade band on the cover / chapter hero)

Every one of these is derived from just the two picked colours, so ANY custom pair behaves exactly like a preset.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Optional

_HEX_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")


def normalize_hex(value: Optional[str], fallback: str) -> str:
    """Return a clean upper-case 6-digit hex (no '#'), or the fallback if invalid."""
    m = _HEX_RE.match((value or "").strip())
    return m.group(1).upper() if m else fallback.strip().lstrip("#").upper()


def is_valid_hex(value: Optional[str]) -> bool:
    return bool(_HEX_RE.match((value or "").strip()))


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.strip().lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rgb_to_hex(rgb) -> str:
    return "".join(f"{max(0, min(255, int(round(c)))):02X}" for c in rgb)


def mix_with_white(h: str, t: float) -> str:
    """t=0 -> original colour, t=1 -> white."""
    r, g, b = hex_to_rgb(h)
    return rgb_to_hex((r + (255 - r) * t, g + (255 - g) * t, b + (255 - b) * t))


def darken(h: str, factor: float) -> str:
    r, g, b = hex_to_rgb(h)
    return rgb_to_hex((r * factor, g * factor, b * factor))


@dataclass(frozen=True)
class Theme:
    name: str
    primary: str          # hex, no '#'  (orange in the classic theme)
    secondary: str        # hex, no '#'  (blue in the classic theme)
    primary_dark: str
    soft_primary: str
    soft_secondary: str

    def rgb(self, field: str) -> tuple[int, int, int]:
        return hex_to_rgb(getattr(self, field))

    def rgba(self, field: str, alpha: int = 255) -> tuple[int, int, int, int]:
        r, g, b = self.rgb(field)
        return r, g, b, alpha

    def tint(self, field: str, t: float, alpha: int = 255) -> tuple[int, int, int, int]:
        r, g, b = hex_to_rgb(mix_with_white(getattr(self, field), t))
        return r, g, b, alpha

    def palette(self) -> dict[str, str]:
        """role -> hex (no '#') for every theme-owned colour."""
        return {f: getattr(self, f) for f in THEME_COLOR_FIELDS}

    @property
    def primary_css(self) -> str:
        return f"#{self.primary}"

    @property
    def secondary_css(self) -> str:
        return f"#{self.secondary}"


# Colour fields a theme owns. These are the ONLY theme-derived colours that can appear in the vector layer of a
# rendered PDF, so a palette change = replacing exactly these five values (see viewer.recolor_pdf).
THEME_COLOR_FIELDS = ("primary", "secondary", "soft_primary", "soft_secondary", "primary_dark")

THEME_ROLE_USAGE: dict[str, str] = {
    "primary": "cover hero, chapter separator, header/footer bars, H1, learning-objectives box, completion banner fill",
    "secondary": "cover wave/accents, header bottom line, H2, table header row, TOC heading, banner borders",
    "soft_primary": "light box / alternating-row backgrounds derived from primary",
    "soft_secondary": "light box / alternating-row backgrounds derived from secondary",
    "primary_dark": "darker shade band of the primary hero shapes",
}


DEFAULT_THEME = Theme(
    name="AISECT Classic Orange & Blue",
    primary="E36C0A",
    secondary="124395",
    primary_dark="CD5C05",
    soft_primary="FDF3EA",
    soft_secondary="EBF1FA",
)

# name -> (primary, secondary)
PRESETS: dict[str, tuple[str, str]] = {
    "AISECT Classic Orange & Blue": ("E36C0A", "124395"),
    "AISECT Royal Blue & Gold": ("124395", "D4AF37"),   # true Royal Blue banner + rich Gold accent
    "Emerald Academic": ("0F766E", "1E3A8A"),
    "Modern Coral & Navy": ("E11D48", "0F172A"),
}


def make_theme(primary: Optional[str], secondary: Optional[str], name: Optional[str] = None) -> Theme:
    """Build a theme from two hex colours (derives dark + soft tints)."""
    p = normalize_hex(primary, DEFAULT_THEME.primary)
    s = normalize_hex(secondary, DEFAULT_THEME.secondary)
    if (p, s) == (DEFAULT_THEME.primary, DEFAULT_THEME.secondary):
        return DEFAULT_THEME
    label = name
    if not label:
        label = next((n for n, (pp, ss) in PRESETS.items() if (pp, ss) == (p, s)), "Custom palette")
    return Theme(
        name=label,
        primary=p,
        secondary=s,
        primary_dark=darken(p, 0.90),
        soft_primary=mix_with_white(p, 0.92),
        soft_secondary=mix_with_white(s, 0.92),
    )


def theme_pairs(base: Theme, new: Theme) -> list[tuple[str, str]]:
    """(base_hex, new_hex) for every theme-owned colour that actually changes.

    Used to rewrite colours in an already-rendered PDF. Duplicate base colours (e.g. a custom pair whose
    primary equals another role) keep the first mapping, and identical pairs are skipped.
    """
    seen: set[str] = set()
    pairs: list[tuple[str, str]] = []
    for field in THEME_COLOR_FIELDS:
        b, n = getattr(base, field), getattr(new, field)
        if b == n or b in seen:
            continue
        seen.add(b)
        pairs.append((b, n))
    return pairs
