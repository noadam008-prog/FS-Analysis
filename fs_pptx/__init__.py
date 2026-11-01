"""fs_pptx – build PowerPoint decks from an official template with python-pptx.

    from fs_pptx import Deck
    deck = Deck("templates/official.potx", footer_text="Confidential", slide_numbers=True)
    deck.title_slide("FY2026 Results", "Board meeting")
    s = deck.add_slide("content", "Income statement")
    s.table(df, number_format="{:,.0f}", total_rows=[-1])
    deck.save("out/results.pptx")
"""

from .deck import CHART_TYPES, DEFAULT_LAYOUT_ALIASES, Deck, SlideBuilder
from .style import Palette, Rect, format_value, rect_in, split_rect
from .template import describe_layouts, format_layouts, open_template, remove_all_slides

__all__ = [
    "CHART_TYPES",
    "DEFAULT_LAYOUT_ALIASES",
    "Deck",
    "Palette",
    "Rect",
    "SlideBuilder",
    "describe_layouts",
    "format_layouts",
    "format_value",
    "open_template",
    "rect_in",
    "remove_all_slides",
    "split_rect",
]
