"""Template-driven deck builder on top of python-pptx.

Instead of drawing every slide from scratch, ``Deck`` opens the official
template, picks slide *layouts* from it by name, and fills the layout's
placeholders. Anything placed on a slide (tables, charts, KPI tiles, images)
lands inside the placeholder areas the template designer defined and uses the
template's theme colours and fonts.
"""

from __future__ import annotations

import copy
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .style import (
    Palette,
    Rect,
    add_rich_text,
    apply_color,
    fill_solid,
    format_value,
    is_number,
    rect_in,
    set_bullet,
    set_cell_border,
    split_rect,
)
from .template import open_template, remove_all_slides

# Logical layout names -> candidate layout names commonly used in templates.
DEFAULT_LAYOUT_ALIASES: dict[str, list[str]] = {
    "title": ["Title Slide", "Title", "Cover", "Title Page"],
    "section": ["Section Header", "Section", "Divider", "Section Divider", "Chapter"],
    "content": ["Title and Content", "Title & Content", "Content", "Title, Content", "Text"],
    "two_content": ["Two Content", "Two Columns", "2 Content", "Two Column"],
    "comparison": ["Comparison"],
    "title_only": ["Title Only", "Title only", "Headline Only"],
    "blank": ["Blank", "Empty"],
    "picture": ["Picture with Caption", "Picture", "Image"],
    "closing": ["Closing", "End", "Thank You", "Back Cover"],
}

_TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}
_CONTENT_TYPES = {
    PP_PLACEHOLDER.OBJECT,
    PP_PLACEHOLDER.BODY,
    PP_PLACEHOLDER.TABLE,
    PP_PLACEHOLDER.CHART,
    PP_PLACEHOLDER.PICTURE,
    PP_PLACEHOLDER.VERTICAL_BODY,
    PP_PLACEHOLDER.VERTICAL_OBJECT,
}
_TEXT_TYPES = {PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.VERTICAL_BODY, PP_PLACEHOLDER.VERTICAL_OBJECT}

CHART_TYPES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
    "stacked_column_100": XL_CHART_TYPE.COLUMN_STACKED_100,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
    "stacked_bar_100": XL_CHART_TYPE.BAR_STACKED_100,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "line_plain": XL_CHART_TYPE.LINE,
    "area": XL_CHART_TYPE.AREA,
    "stacked_area": XL_CHART_TYPE.AREA_STACKED,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
}


def _ph_type(ph):
    try:
        return ph.placeholder_format.type
    except ValueError:
        return None


def _rect_of(shape) -> Rect:
    return Rect(shape.left, shape.top, shape.width, shape.height)


def _as_rect(area) -> Rect | None:
    if isinstance(area, Rect):
        return area
    if isinstance(area, (tuple, list)) and len(area) == 4 and all(isinstance(v, (int, float)) for v in area):
        return rect_in(*area)
    return None


# =========================================================================== Deck


class Deck:
    """A presentation built from an official template.

    Parameters
    ----------
    template:
        Path to the .pptx/.potx template. ``None`` uses python-pptx's built-in
        default template (handy for tests).
    keep_existing_slides:
        Templates often ship with sample slides; by default they are removed.
    layout_map:
        Map logical names to your template's layout names, e.g.
        ``{"content": "1_Title + Text", "section": "Divider Blue"}``.
    palette:
        Colours for KPI tiles, waterfall bars, total-row rules, etc. Defaults
        to theme colours so output follows the template.
    footer_text / slide_numbers / date_text:
        python-pptx does not copy footer placeholders onto new slides; these
        options do it for you.
    """

    def __init__(
        self,
        template: str | Path | None = None,
        *,
        keep_existing_slides: bool = False,
        layout_map: dict[str, str | int] | None = None,
        palette: Palette | None = None,
        footer_text: str | None = None,
        slide_numbers: bool = False,
        date_text: str | None = None,
    ):
        self.template_path = Path(template) if template else None
        self.prs = open_template(template) if template else Presentation()
        if not keep_existing_slides:
            remove_all_slides(self.prs)
        self.layout_map = dict(layout_map or {})
        self.palette = palette or Palette()
        self.footer_text = footer_text
        self.slide_numbers = slide_numbers
        self.date_text = date_text
        self.body_rect = self._default_body_rect()

    # ------------------------------------------------------------------ layouts

    @property
    def all_layouts(self):
        return [layout for master in self.prs.slide_masters for layout in master.slide_layouts]

    @property
    def layout_names(self) -> list[str]:
        return [layout.name for layout in self.all_layouts]

    @property
    def slide_width(self) -> int:
        return self.prs.slide_width

    @property
    def slide_height(self) -> int:
        return self.prs.slide_height

    def layout(self, name: str | int):
        """Find a layout by index, exact name, ``layout_map`` alias, built-in alias or substring."""
        layouts = self.all_layouts
        if isinstance(name, int):
            return layouts[name]
        if name in self.layout_map:
            target = self.layout_map[name]
            if isinstance(target, int):
                return layouts[target]
            name = target

        by_name = {layout.name.strip().lower(): layout for layout in layouts}
        key = name.strip().lower()
        if key in by_name:
            return by_name[key]
        for candidate in DEFAULT_LAYOUT_ALIASES.get(key, []):
            if candidate.lower() in by_name:
                return by_name[candidate.lower()]
        for layout in layouts:
            if key in layout.name.lower():
                return layout
        raise KeyError(f"No layout matching {name!r}. Available layouts: {self.layout_names}")

    def has_layout(self, name: str | int) -> bool:
        try:
            self.layout(name)
            return True
        except (KeyError, IndexError):
            return False

    def _default_body_rect(self) -> Rect:
        """Main content area: the body placeholder of the 'content' layout."""
        try:
            layout = self.layout("content")
            candidates = [ph for ph in layout.placeholders if _ph_type(ph) in _CONTENT_TYPES]
            if candidates:
                main = max(candidates, key=lambda p: p.width * p.height)
                return _rect_of(main)
        except KeyError:
            pass
        margin = Inches(0.5)
        top = Inches(1.5)
        return Rect(margin, top, self.slide_width - 2 * margin, self.slide_height - top - Inches(0.75))

    # ------------------------------------------------------------------ slides

    def add_slide(self, layout: str | int = "content", title: str | None = None) -> "SlideBuilder":
        slide_layout = self.layout(layout)
        slide = self.prs.slides.add_slide(slide_layout)
        self._add_footer_placeholders(slide, slide_layout)
        builder = SlideBuilder(self, slide)
        if title is not None:
            builder.title(title)
        return builder

    def _add_footer_placeholders(self, slide, layout) -> None:
        wanted = {}
        if self.slide_numbers:
            wanted[PP_PLACEHOLDER.SLIDE_NUMBER] = None
        if self.footer_text:
            wanted[PP_PLACEHOLDER.FOOTER] = self.footer_text
        if self.date_text:
            wanted[PP_PLACEHOLDER.DATE] = self.date_text
        if not wanted:
            return
        existing = {_ph_type(ph) for ph in slide.placeholders}
        for ph in layout.placeholders:
            ph_type = _ph_type(ph)
            if ph_type not in wanted or ph_type in existing:
                continue
            slide.shapes._spTree.append(copy.deepcopy(ph._element))
            text = wanted[ph_type]
            if text is not None:
                slide.placeholders[ph.placeholder_format.idx].text_frame.text = text

    # Convenience one-liners ------------------------------------------------

    def title_slide(self, title: str, subtitle: str | None = None) -> "SlideBuilder":
        s = self.add_slide("title", title)
        if subtitle:
            s.subtitle(subtitle)
        return s

    def section(self, title: str, subtitle: str | None = None) -> "SlideBuilder":
        s = self.add_slide("section", title)
        if subtitle:
            s.subtitle(subtitle)
        return s

    def bullet_slide(self, title: str, bullets, **kw) -> "SlideBuilder":
        s = self.add_slide("content", title)
        s.bullets(bullets, **kw)
        return s

    def table_slide(self, title: str, data, *, source: str | None = None, **kw) -> "SlideBuilder":
        s = self.add_slide("content" if self.has_layout("content") else "title_only", title)
        s.table(data, **kw)
        if source:
            s.source(source)
        return s

    def chart_slide(self, title: str, kind: str, data, *, source: str | None = None, **kw) -> "SlideBuilder":
        s = self.add_slide("content" if self.has_layout("content") else "title_only", title)
        s.chart(kind, data, **kw)
        if source:
            s.source(source)
        return s

    # ------------------------------------------------------------------ output

    def save(self, path: str | Path, *, remove_empty_placeholders: bool = True) -> Path:
        """Save the deck. Empty placeholders ("Click to add text") are removed by default."""
        if remove_empty_placeholders:
            for slide in self.prs.slides:
                for ph in list(slide.placeholders):
                    if ph.has_text_frame and not ph.text_frame.text.strip():
                        ph._element.getparent().remove(ph._element)
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(path))
        return path

    def layout_guide(self, path: str | Path) -> Path:
        """Write a deck with one slide per layout, every placeholder labelled with its idx/type.

        Open it next to your template to decide which layout and idx to use.
        """
        guide = open_template(self.template_path) if self.template_path else Presentation()
        remove_all_slides(guide)
        for i, layout in enumerate(layout for m in guide.slide_masters for layout in m.slide_layouts):
            slide = guide.slides.add_slide(layout)
            for ph in slide.placeholders:
                if ph.has_text_frame:
                    pf = ph.placeholder_format
                    ph.text_frame.text = f"idx={pf.idx}  {pf.type.name if pf.type else '?'}"
            box = slide.shapes.add_textbox(Inches(0.1), Inches(0.05), guide.slide_width - Inches(0.2), Inches(0.35))
            p = box.text_frame.paragraphs[0]
            p.text = f"Layout {i}: {layout.name}"
            p.runs[0].font.size = Pt(12)
            p.runs[0].font.bold = True
            apply_color(p.runs[0].font.color, "#C00000")
        path = Path(path)
        guide.save(str(path))
        return path


# =========================================================================== SlideBuilder


class SlideBuilder:
    """Fills one slide. Each ``area=`` argument accepts:

    * ``None`` – the next unused content placeholder of the layout (left to
      right, top to bottom), falling back to the deck's main body area;
    * an ``int`` – a specific placeholder ``idx`` (see ``python -m fs_pptx inspect``);
    * a ``Rect`` (e.g. from :meth:`split`) or an ``(left, top, width, height)``
      tuple in inches.
    """

    def __init__(self, deck: Deck, slide):
        self.deck = deck
        self.slide = slide
        self._used: set[int] = set()

    @property
    def shapes(self):
        return self.slide.shapes

    @property
    def palette(self) -> Palette:
        return self.deck.palette

    # ------------------------------------------------------------- placeholders

    def placeholder(self, idx: int):
        for ph in self.slide.placeholders:
            if ph.placeholder_format.idx == idx:
                return ph
        raise KeyError(f"Slide has no placeholder idx={idx}; available: {[p.placeholder_format.idx for p in self.slide.placeholders]}")

    def _free_content_placeholders(self):
        phs = [
            ph
            for ph in self.slide.placeholders
            if _ph_type(ph) in _CONTENT_TYPES and ph.placeholder_format.idx not in self._used
        ]
        return sorted(phs, key=lambda p: (p.top, p.left))

    def _resolve(self, area):
        """Return ``(rect, placeholder_or_None)`` for an ``area`` argument."""
        rect = _as_rect(area)
        if rect is not None:
            return rect, None
        if isinstance(area, int):
            ph = self.placeholder(area)
            return _rect_of(ph), ph
        if area is None:
            free = self._free_content_placeholders()
            if free:
                return _rect_of(free[0]), free[0]
            return self.deck.body_rect, None
        raise TypeError(f"Unsupported area: {area!r}")

    def _consume(self, ph, remove: bool = True) -> None:
        if ph is None:
            return
        self._used.add(ph.placeholder_format.idx)
        if remove:
            ph._element.getparent().remove(ph._element)

    def split(self, n: int, direction: str = "h", area=None, gap: float = 0.25) -> list[Rect]:
        """Split a content area into ``n`` columns ("h") or rows ("v").

        The underlying placeholder is consumed; pass the returned rects as
        ``area=`` to other methods.
        """
        rect, ph = self._resolve(area)
        self._consume(ph)
        return split_rect(rect, n, direction, gap)

    # --------------------------------------------------------------------- text

    def title(self, text: str):
        for ph in self.slide.placeholders:
            if _ph_type(ph) in _TITLE_TYPES:
                ph.text_frame.text = text
                self._used.add(ph.placeholder_format.idx)
                return ph
        box = self.text(text, rect_in(0.5, 0.3, Inches(self.deck.slide_width).inches - 1.0, 0.9), size=28, bold=True)
        return box

    def subtitle(self, text: str):
        candidates = [ph for ph in self.slide.placeholders if _ph_type(ph) == PP_PLACEHOLDER.SUBTITLE]
        if not candidates:
            candidates = [
                ph
                for ph in self._free_content_placeholders()
                if _ph_type(ph) == PP_PLACEHOLDER.BODY
            ]
        if candidates:
            ph = candidates[0]
            ph.text_frame.text = text
            self._used.add(ph.placeholder_format.idx)
            return ph
        r = self.deck.body_rect
        return self.text(text, Rect(r.left, r.top, r.width, Inches(0.6)), size=18)

    def bullets(self, items, area=None, *, size: float | None = None, char: str = "•"):
        """Bulleted list. ``items`` may contain strings, ``(text, level)`` tuples or
        nested lists (children of the preceding item). ``**bold**`` is supported.

        In a text placeholder the template's own bullet styles are used.
        """
        flat = list(_flatten_bullets(items))
        rect, ph = self._resolve(area)
        if ph is not None and _ph_type(ph) in _TEXT_TYPES:
            self._consume(ph, remove=False)
            tf = ph.text_frame
            tf.clear()
            native = True
        else:
            self._consume(ph)
            tf = self.shapes.add_textbox(*rect).text_frame
            tf.word_wrap = True
            native = False

        for i, (text, level) in enumerate(flat):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            add_rich_text(p, text)
            p.level = level
            if not native:
                set_bullet(p, char=char, level=level)
            if size:
                for r in p.runs:
                    r.font.size = Pt(size - 2 * level)
        return tf

    def text(
        self,
        text: str,
        area=None,
        *,
        size: float = 14,
        bold: bool = False,
        color=None,
        align: str = "left",
        anchor: str = "top",
    ):
        """Free text box (supports ``\\n`` for paragraphs and ``**bold**``)."""
        rect, ph = self._resolve(area)
        self._consume(ph)
        box = self.shapes.add_textbox(*rect)
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        for i, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = _ALIGN[align]
            add_rich_text(p, line)
            for r in p.runs:
                r.font.size = Pt(size)
                if bold:
                    r.font.bold = True
                if color is not None:
                    apply_color(r.font.color, color)
        return box

    def source(self, text: str, *, size: float = 9):
        """Small source / footnote line directly below the main body area."""
        body = self.deck.body_rect
        height = Inches(0.3)
        top = body.top + body.height + Inches(0.02)
        if top + height > self.deck.slide_height:
            top = self.deck.slide_height - height - Inches(0.05)
        return self.text(text, Rect(body.left, top, body.width, height), size=size, color=self.palette.muted)

    def notes(self, text: str) -> None:
        self.slide.notes_slide.notes_text_frame.text = text

    # -------------------------------------------------------------------- table

    def table(
        self,
        data,
        area=None,
        *,
        index: bool | None = None,
        header: bool = True,
        number_format: str | None = None,
        col_formats: dict | None = None,
        negatives: str = "parens",
        total_rows=(),
        bold_rows=(),
        highlight_rows=(),
        col_widths=None,
        font_size: float = 11,
        first_col_bold: bool = False,
        banding: bool = True,
        style_id: str | None = None,
    ):
        """Formatted table from a pandas DataFrame or a list of rows.

        * ``data`` – DataFrame, or list of rows (first row is the header when
          ``header=True``).
        * ``number_format`` / ``col_formats`` – ``str.format`` specs, e.g.
          ``"{:,.0f}"``; ``col_formats`` maps column name or position to a spec.
        * ``negatives="parens"`` shows ``-12`` as ``(12)``.
        * ``total_rows`` – data-row indices (negative allowed) rendered bold with a
          rule above, e.g. ``total_rows=[-1]``.
        * ``col_widths`` – relative weights or inches per column.
        * ``style_id`` – a PowerPoint table-style GUID; by default the template
          theme's "Medium Style 2 – Accent 1" is used.
        """
        rows, has_header = _table_rows(data, index=index, header=header)
        n_rows, n_cols = len(rows), max(len(r) for r in rows)
        n_data = n_rows - (1 if has_header else 0)

        header_row = rows[0] if has_header else [None] * n_cols
        fmts = [number_format] * n_cols
        for key, spec in (col_formats or {}).items():
            pos = key if isinstance(key, int) else header_row.index(key)
            fmts[pos] = spec

        def norm(indices):
            return {i % n_data for i in indices} if n_data else set()

        totals, bolds, highlights = norm(total_rows), norm(bold_rows), norm(highlight_rows)

        rect, ph = self._resolve(area)
        row_h = min(int(Pt(font_size * 2.3)), rect.height // max(n_rows, 1))
        if ph is not None and hasattr(ph, "insert_table"):
            self._consume(ph, remove=False)
            frame = ph.insert_table(n_rows, n_cols)
        else:
            self._consume(ph)
            frame = self.shapes.add_table(n_rows, n_cols, rect.left, rect.top, rect.width, row_h * n_rows)
        table = frame.table

        if style_id:
            frame._element.graphic.graphicData.tbl.tblPr.find(qn("a:tableStyleId")).text = style_id
        table.first_row = has_header
        table.horz_banding = banding
        table.first_col = False

        weights = list(col_widths) if col_widths else ([2.2] + [1] * (n_cols - 1) if n_cols > 2 else [1] * n_cols)
        total_w = sum(weights)
        for i, w in enumerate(weights[:n_cols]):
            table.columns[i].width = int(rect.width * w / total_w)
        for row in table.rows:
            row.height = row_h

        for r, values in enumerate(rows):
            data_r = r - 1 if has_header else r
            is_header = has_header and r == 0
            for c in range(n_cols):
                value = values[c] if c < len(values) else ""
                cell = table.cell(r, c)
                cell.margin_left = cell.margin_right = Inches(0.06)
                cell.margin_top = cell.margin_bottom = Inches(0.02)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                if is_header:
                    p.text = "" if value is None else str(value)
                else:
                    p.text = format_value(value, fmts[c], negatives) if value != "" else ""
                numeric = is_number(value) or (is_header and c > 0 and _column_is_numeric(rows, c, has_header))
                p.alignment = PP_ALIGN.RIGHT if numeric else PP_ALIGN.LEFT
                for run in p.runs:
                    run.font.size = Pt(font_size)
                    if not is_header and (data_r in totals or data_r in bolds or (first_col_bold and c == 0)):
                        run.font.bold = True
                if not is_header and data_r in totals:
                    set_cell_border(cell, "T", 1.25, self.palette.rule)
                if not is_header and data_r in highlights:
                    fill_solid(cell.fill, self.palette.secondary)
        return frame

    # -------------------------------------------------------------------- charts

    def chart(
        self,
        kind: str,
        data,
        area=None,
        *,
        categories=None,
        number_format: str | None = None,
        data_labels: bool = False,
        legend: bool | None = None,
        title: str | None = None,
        font_size: float = 11,
        colors=None,
        gap_width: int | None = None,
        gridlines: bool = True,
        show_percent: bool = False,
    ):
        """Native (editable) PowerPoint chart.

        ``kind``: one of ``CHART_TYPES`` – column, stacked_column, bar, line,
        area, pie, doughnut, ... ``data``: a DataFrame (index = categories,
        columns = series), a ``{series_name: values}`` dict, or a list of values
        (single series); the last two need ``categories``. ``number_format`` is
        an Excel format such as ``'#,##0'``, ``'0.0%'`` or ``'$#,##0,,"m"'``.
        Series colours follow the template theme unless ``colors`` is given.
        """
        if kind not in CHART_TYPES:
            raise ValueError(f"Unknown chart kind {kind!r}; choose from {sorted(CHART_TYPES)}")
        cats, series = _chart_series(data, categories)
        chart_data = CategoryChartData(number_format=number_format) if number_format else CategoryChartData()
        chart_data.categories = cats
        for name, values in series.items():
            chart_data.add_series(str(name), [None if v is None else float(v) for v in values])

        chart = self._place_chart(CHART_TYPES[kind], chart_data, area)
        chart.font.size = Pt(font_size)
        pie_like = kind in ("pie", "doughnut")

        if title:
            chart.has_title = True
            chart.chart_title.text_frame.text = title
            chart.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(font_size + 2)
        else:
            chart.has_title = False

        show_legend = legend if legend is not None else (pie_like or len(series) > 1)
        chart.has_legend = show_legend
        if show_legend:
            chart.legend.position = XL_LEGEND_POSITION.RIGHT if pie_like else XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False

        plot = chart.plots[0]
        if gap_width is not None and hasattr(plot, "gap_width"):
            plot.gap_width = gap_width
        if kind.startswith("stacked") and hasattr(plot, "overlap"):
            plot.overlap = 100

        if data_labels or show_percent:
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.font.size = Pt(font_size - 1)
            if show_percent and pie_like:
                dl.show_percentage = True
                dl.show_value = False
                dl.number_format = "0%"
                dl.number_format_is_linked = False
            elif number_format:
                dl.number_format = number_format
                dl.number_format_is_linked = False

        if not pie_like:
            va = chart.value_axis
            va.has_major_gridlines = gridlines
            if number_format:
                va.tick_labels.number_format = number_format
                va.tick_labels.number_format_is_linked = False

        if colors:
            if pie_like:
                for i, point in enumerate(plot.series[0].points):
                    fill_solid(point.format.fill, colors[i % len(colors)])
            else:
                for s, color in zip(plot.series, colors):
                    if kind.startswith("line"):
                        apply_color(s.format.line.color, color)
                        s.format.line.width = Pt(2.25)
                    else:
                        fill_solid(s.format.fill, color)
        return chart

    def waterfall(
        self,
        labels,
        values,
        area=None,
        *,
        totals=(0, -1),
        number_format: str = "#,##0",
        font_size: float = 11,
        data_labels: bool = True,
        gap_width: int = 60,
    ):
        """Waterfall / bridge chart (e.g. EBITDA bridge, revenue walk).

        ``values`` at the ``totals`` positions are absolute levels (pass ``None``
        to have the running total computed); every other value is a change.
        Built as a stacked column chart with an invisible base series, so it is
        editable in any PowerPoint version. Assumes the running total stays >= 0.
        """
        n = len(labels)
        if len(values) != n:
            raise ValueError("labels and values must have the same length")
        total_pos = {t % n for t in totals}

        base, up, down, tot = [], [], [], []
        running = 0.0
        for i, v in enumerate(values):
            if i in total_pos:
                level = running if v is None else float(v)
                running = level
                base.append(0.0), up.append(0.0), down.append(0.0), tot.append(level)
            else:
                v = float(v)
                start, end = running, running + v
                base.append(min(start, end))
                up.append(v if v > 0 else 0.0)
                down.append(-v if v < 0 else 0.0)
                tot.append(0.0)
                running = end

        chart_data = CategoryChartData()
        chart_data.categories = list(labels)
        chart_data.add_series("Base", base)
        chart_data.add_series("Increase", up)
        chart_data.add_series("Decrease", down)
        chart_data.add_series("Total", tot)

        chart = self._place_chart(XL_CHART_TYPE.COLUMN_STACKED, chart_data, area)
        chart.font.size = Pt(font_size)
        chart.has_legend = False
        chart.has_title = False
        plot = chart.plots[0]
        plot.gap_width = gap_width
        plot.overlap = 100

        s_base, s_up, s_down, s_tot = plot.series
        s_base.format.fill.background()
        s_base.format.line.fill.background()
        for s, color in ((s_up, self.palette.positive), (s_down, self.palette.negative), (s_tot, self.palette.total)):
            fill_solid(s.format.fill, color)
            s.format.line.fill.background()

        hide_zero = f"{number_format};-{number_format};;"
        if data_labels:
            for s, fmt in ((s_up, f"+{number_format};-{number_format};;"), (s_down, f"-{number_format};{number_format};;"), (s_tot, hide_zero)):
                s.data_labels.show_value = True
                s.data_labels.number_format = fmt
                s.data_labels.number_format_is_linked = False
                s.data_labels.font.size = Pt(font_size - 1)
                s.data_labels.position = XL_LABEL_POSITION.INSIDE_END if s is s_tot else XL_LABEL_POSITION.CENTER

        va = chart.value_axis
        va.tick_labels.number_format = number_format
        va.tick_labels.number_format_is_linked = False
        va.has_major_gridlines = True
        return chart

    def _place_chart(self, chart_type, chart_data, area):
        rect, ph = self._resolve(area)
        if ph is not None and hasattr(ph, "insert_chart"):
            self._consume(ph, remove=False)
            return ph.insert_chart(chart_type, chart_data).chart
        self._consume(ph)
        return self.shapes.add_chart(chart_type, *rect, chart_data).chart

    # ------------------------------------------------------------------ visuals

    def image(self, path: str | Path, area=None, *, fit: str = "contain"):
        """Picture. In a picture placeholder it is cropped to fill (template
        behaviour); elsewhere ``fit="contain"`` keeps the aspect ratio and
        centres it, ``fit="stretch"`` fills the area."""
        rect, ph = self._resolve(area)
        if ph is not None and hasattr(ph, "insert_picture"):
            self._consume(ph, remove=False)
            return ph.insert_picture(str(path))
        self._consume(ph)
        if fit == "stretch":
            return self.shapes.add_picture(str(path), *rect)
        with Image.open(path) as im:
            iw, ih = im.size
        scale = min(rect.width / iw, rect.height / ih)
        w, h = int(iw * scale), int(ih * scale)
        return self.shapes.add_picture(
            str(path), rect.left + (rect.width - w) // 2, rect.top + (rect.height - h) // 2, w, h
        )

    def kpis(
        self,
        items,
        area=None,
        *,
        style: str = "outline",
        height: float | None = 1.5,
        gap: float = 0.25,
        value_size: float = 28,
        label_size: float = 12,
    ):
        """Row of KPI tiles.

        ``items``: dicts ``{"label", "value", "delta"?, "good"?}`` or tuples
        ``(label, value[, delta[, good]])``. ``good`` (default: inferred from a
        leading '+'/'-' in ``delta``) colours the delta green or red.
        ``style``: ``"outline"`` (primary border) or ``"solid"`` (primary fill).
        ``height`` in inches (``None`` = whole area). Returns the shapes and the
        unused rect below the tiles as ``(shapes, remaining_rect)``.
        """
        rect, ph = self._resolve(area)
        self._consume(ph)
        tile_h = rect.height if height is None else min(Inches(height), rect.height)
        row = Rect(rect.left, rect.top, rect.width, tile_h)
        tiles = split_rect(row, len(items), "h", gap)
        shapes = []
        for tile, item in zip(tiles, items):
            label, value, delta, good = _kpi_fields(item)
            shp = _plain_shape(self.shapes, MSO_SHAPE.ROUNDED_RECTANGLE, tile)
            shp.adjustments[0] = 0.08
            if style == "solid":
                fill_solid(shp.fill, self.palette.primary)
                shp.line.fill.background()
                main_color = self.palette.on_primary
                delta_color = self.palette.on_primary
            else:
                shp.fill.background()
                apply_color(shp.line.color, self.palette.primary)
                shp.line.width = Pt(1.5)
                main_color = self.palette.primary
                delta_color = None if good is None else (self.palette.positive if good else self.palette.negative)

            tf = shp.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            lines = [(str(value), value_size, True, main_color), (label, label_size, False, main_color if style == "solid" else self.palette.text)]
            if delta:
                arrow = "" if good is None else ("▲ " if good else "▼ ")
                lines.append((arrow + str(delta), label_size, True, delta_color or self.palette.muted))
            for i, (txt, size, bold, color) in enumerate(lines):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                r = p.add_run()
                r.text = txt
                r.font.size = Pt(size)
                r.font.bold = bold
                apply_color(r.font.color, color)
            shapes.append(shp)
        remaining = Rect(rect.left, rect.top + tile_h + Inches(gap), rect.width, max(rect.height - tile_h - Inches(gap), 0))
        return shapes, remaining

    def callout(self, text: str, area=None, *, size: float = 14, style: str = "solid"):
        """Highlighted key-message box (e.g. "So what" / takeaway)."""
        rect, ph = self._resolve(area)
        self._consume(ph)
        shp = _plain_shape(self.shapes, MSO_SHAPE.RECTANGLE, rect)
        if style == "solid":
            fill_solid(shp.fill, self.palette.primary)
            shp.line.fill.background()
            color = self.palette.on_primary
        else:
            shp.fill.background()
            apply_color(shp.line.color, self.palette.primary)
            shp.line.width = Pt(1.5)
            color = self.palette.text
        tf = shp.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        for i, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            add_rich_text(p, line)
            for r in p.runs:
                r.font.size = Pt(size)
                apply_color(r.font.color, color)
        return shp


# =========================================================================== helpers

_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}


def _plain_shape(shapes, shape_type, rect):
    """Autoshape without python-pptx's default theme style (which adds shadows
    and white text); fill, line and font colours are then set explicitly."""
    shp = shapes.add_shape(shape_type, *rect)
    style = shp._element.find(qn("p:style"))
    if style is not None:
        shp._element.remove(style)
    return shp


def _flatten_bullets(items, level: int = 0):
    for item in items:
        if isinstance(item, (list, tuple)) and item and not isinstance(item[0], str):
            yield from _flatten_bullets(item, level + 1)
        elif isinstance(item, tuple) and len(item) == 2 and isinstance(item[1], int):
            yield item[0], item[1]
        elif isinstance(item, list):
            yield from _flatten_bullets(item, level + 1)
        else:
            yield str(item), level


def _table_rows(data, index, header):
    try:
        import pandas as pd
    except ImportError:  # pragma: no cover
        pd = None
    if pd is not None and isinstance(data, pd.DataFrame):
        if index is None:
            index = not isinstance(data.index, pd.RangeIndex)
        body = [list(r) for r in data.itertuples(index=index, name=None)]
        cols = [str(c) for c in data.columns]
        head = ([str(data.index.name or "")] + cols) if index else cols
        return [head] + body, True
    rows = [list(r) for r in data]
    return rows, header


def _column_is_numeric(rows, c, has_header) -> bool:
    vals = [r[c] for r in rows[1 if has_header else 0 :] if c < len(r) and r[c] not in (None, "")]
    return bool(vals) and all(is_number(v) for v in vals)


def _chart_series(data, categories):
    try:
        import pandas as pd
    except ImportError:  # pragma: no cover
        pd = None
    if pd is not None and isinstance(data, pd.DataFrame):
        return [str(c) for c in data.index], {c: list(data[c]) for c in data.columns}
    if pd is not None and isinstance(data, pd.Series):
        return [str(c) for c in data.index], {data.name or "Series 1": list(data)}
    if categories is None:
        raise ValueError("categories is required when data is not a DataFrame/Series")
    if isinstance(data, dict):
        return list(categories), dict(data)
    return list(categories), {"Series 1": list(data)}


def _kpi_fields(item):
    if isinstance(item, dict):
        label, value, delta, good = item["label"], item["value"], item.get("delta"), item.get("good")
    else:
        item = tuple(item) + (None,) * (4 - len(item))
        label, value, delta, good = item[:4]
    if good is None and isinstance(delta, str) and delta.strip()[:1] in "+-":
        good = delta.strip().startswith("+")
    return label, value, delta, good
