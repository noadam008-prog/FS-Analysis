"""Colour, number-format and low-level XML helpers shared by the builders."""

from __future__ import annotations

import math
import re
from collections import namedtuple
from dataclasses import dataclass, field
from numbers import Number

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches

# A rectangle on the slide, in EMU.
Rect = namedtuple("Rect", "left top width height")


def rect_in(left: float, top: float, width: float, height: float) -> Rect:
    """Build a ``Rect`` from inches."""
    return Rect(Inches(left), Inches(top), Inches(width), Inches(height))


def split_rect(rect: Rect, n: int, direction: str = "h", gap: float = 0.25) -> list[Rect]:
    """Split ``rect`` into ``n`` equal parts side by side ("h") or stacked ("v").

    ``gap`` is in inches.
    """
    if n < 1:
        raise ValueError("n must be >= 1")
    g = Inches(gap)
    if direction == "h":
        w = (rect.width - g * (n - 1)) // n
        return [Rect(rect.left + i * (w + g), rect.top, w, rect.height) for i in range(n)]
    if direction == "v":
        h = (rect.height - g * (n - 1)) // n
        return [Rect(rect.left, rect.top + i * (h + g), rect.width, h) for i in range(n)]
    raise ValueError("direction must be 'h' or 'v'")


# --------------------------------------------------------------------------- colours

Color = RGBColor | MSO_THEME_COLOR | str


def _to_color(color):
    if isinstance(color, str):
        hexstr = color.lstrip("#")
        if re.fullmatch(r"[0-9a-fA-F]{6}", hexstr):
            return RGBColor.from_string(hexstr.upper())
        try:
            return MSO_THEME_COLOR[color.upper()]
        except KeyError as exc:
            raise ValueError(f"Unknown colour {color!r}: use '#RRGGBB' or a theme name like 'ACCENT_1'") from exc
    return color


def apply_color(color_format, color) -> None:
    """Set a python-pptx ``ColorFormat`` from RGB, a theme colour, '#hex' or theme name."""
    color = _to_color(color)
    if isinstance(color, RGBColor):
        color_format.rgb = color
    else:
        color_format.theme_color = color


def fill_solid(fill, color) -> None:
    fill.solid()
    apply_color(fill.fore_color, color)


@dataclass
class Palette:
    """Colours used by the builders.

    Defaults use the template's *theme* colours, so output automatically follows
    the official branding. Only the positive / negative signals are fixed RGB
    (theme colours rarely include a reliable green and red); override as needed.
    """

    primary: Color = MSO_THEME_COLOR.ACCENT_1
    secondary: Color = MSO_THEME_COLOR.ACCENT_2
    text: Color = MSO_THEME_COLOR.TEXT_1
    muted: Color = MSO_THEME_COLOR.TEXT_2
    on_primary: Color = MSO_THEME_COLOR.BACKGROUND_1
    positive: Color = field(default_factory=lambda: RGBColor(0x2E, 0x7D, 0x32))
    negative: Color = field(default_factory=lambda: RGBColor(0xC6, 0x28, 0x28))
    total: Color = MSO_THEME_COLOR.ACCENT_1
    rule: Color = MSO_THEME_COLOR.TEXT_1


# --------------------------------------------------------------------------- numbers


def format_value(value, fmt: str | None = None, negatives: str = "minus", na: str = "–") -> str:
    """Format a cell value for display.

    ``fmt`` is a ``str.format`` spec such as ``"{:,.0f}"``, ``"{:.1%}"`` or
    ``"${:,.1f}m"``; non-numbers are passed through ``str``. With
    ``negatives="parens"`` negative numbers render as ``(1,234)``.
    """
    if value is None:
        return na
    if isinstance(value, float) and math.isnan(value):
        return na
    if isinstance(value, bool) or not isinstance(value, Number):
        return str(value)
    if fmt is None:
        fmt = "{:,.0f}" if float(value).is_integer() else "{:,.2f}"
    if negatives == "parens" and value < 0:
        return f"({fmt.format(-value)})"
    return fmt.format(value)


def is_number(value) -> bool:
    if isinstance(value, bool) or not isinstance(value, Number):
        return False
    return not (isinstance(value, float) and math.isnan(value))


# --------------------------------------------------------------------------- XML helpers

_TCPR_BORDER_ORDER = ("lnL", "lnR", "lnT", "lnB")


def set_cell_border(cell, side: str = "T", width_pt: float = 1.0, color=MSO_THEME_COLOR.TEXT_1) -> None:
    """Add a solid border to one side ('L', 'R', 'T', 'B') of a table cell."""
    tag = f"ln{side}"
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn(f"a:{tag}")):
        tcPr.remove(old)

    ln = etree.SubElement(tcPr, qn(f"a:{tag}"))
    ln.set("w", str(int(Emu(int(width_pt * 12700)))))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    solid = etree.SubElement(ln, qn("a:solidFill"))
    color = _to_color(color)
    if isinstance(color, RGBColor):
        etree.SubElement(solid, qn("a:srgbClr")).set("val", str(color))
    else:
        etree.SubElement(solid, qn("a:schemeClr")).set("val", _THEME_XML[color])
    etree.SubElement(ln, qn("a:prstDash")).set("val", "solid")

    # Schema order: lnL, lnR, lnT, lnB, ..., fill, ... -> move ln before the
    # first child that must come after it.
    tcPr.remove(ln)
    my_rank = _TCPR_BORDER_ORDER.index(tag)
    for i, child in enumerate(tcPr):
        local = etree.QName(child).localname
        if local not in _TCPR_BORDER_ORDER or _TCPR_BORDER_ORDER.index(local) > my_rank:
            tcPr.insert(i, ln)
            break
    else:
        tcPr.append(ln)


_THEME_XML = {
    MSO_THEME_COLOR.ACCENT_1: "accent1",
    MSO_THEME_COLOR.ACCENT_2: "accent2",
    MSO_THEME_COLOR.ACCENT_3: "accent3",
    MSO_THEME_COLOR.ACCENT_4: "accent4",
    MSO_THEME_COLOR.ACCENT_5: "accent5",
    MSO_THEME_COLOR.ACCENT_6: "accent6",
    MSO_THEME_COLOR.TEXT_1: "tx1",
    MSO_THEME_COLOR.TEXT_2: "tx2",
    MSO_THEME_COLOR.BACKGROUND_1: "bg1",
    MSO_THEME_COLOR.BACKGROUND_2: "bg2",
    MSO_THEME_COLOR.DARK_1: "dk1",
    MSO_THEME_COLOR.DARK_2: "dk2",
    MSO_THEME_COLOR.LIGHT_1: "lt1",
    MSO_THEME_COLOR.LIGHT_2: "lt2",
    MSO_THEME_COLOR.HYPERLINK: "hlink",
    MSO_THEME_COLOR.FOLLOWED_HYPERLINK: "folHlink",
}


def set_bullet(paragraph, char: str = "•", level: int = 0, indent_in: float = 0.25) -> None:
    """Give a paragraph in a plain text box a real bullet (text boxes have none)."""
    pPr = paragraph._p.get_or_add_pPr()
    step = int(Inches(indent_in))
    pPr.set("marL", str(step * (level + 1)))
    pPr.set("indent", str(-step))
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for old in pPr.findall(qn(tag)):
            pPr.remove(old)
    bu = etree.SubElement(pPr, qn("a:buChar"))
    bu.set("char", char)


def add_rich_text(paragraph, text: str) -> None:
    """Add ``text`` to a paragraph, turning ``**bold**`` segments into bold runs."""
    parts = re.split(r"(\*\*.+?\*\*)", text)
    for part in parts:
        if not part:
            continue
        run = paragraph.add_run()
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run.text = part[2:-2]
            run.font.bold = True
        else:
            run.text = part
