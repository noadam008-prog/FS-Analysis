# FS-Analysis – template-driven PowerPoint builder

`fs_pptx` is a thin layer on top of [python-pptx](https://python-pptx.readthedocs.io/).
python-pptx itself is unchanged. Instead of drawing slides from scratch, `fs_pptx`
**opens the official template, reuses its slide layouts and fills their placeholders**.
Tables, charts, KPI tiles and other objects land inside the areas the template designer
defined, and they use the template's theme colours and fonts.

```bash
pip install -r requirements.txt
```

## 1. Look at your template first

```bash
python -m fs_pptx inspect templates/official.potx          # layouts + placeholder idx/positions
python -m fs_pptx guide   templates/official.potx out/guide.pptx   # one labelled slide per layout
```

Open `out/guide.pptx` to see each layout with every placeholder labelled `idx=N TYPE`.

## 2. Build a deck

```python
from fs_pptx import Deck

deck = Deck(
    "templates/official.potx",
    layout_map={"content": "Title and Text", "section": "Divider – Green"},  # only if names differ
    footer_text="Confidential",
    slide_numbers=True,
)

deck.title_slide("FY2026 Results", "Board meeting")
deck.section("Financial performance")
deck.bullet_slide("Highlights", ["Revenue **+8%**", ["Retail +6%", "Online +14%"], "Margin up 60bp"])
deck.table_slide("Income statement", pl_df, number_format="{:,.1f}", total_rows=[2, -1],
                 source="Source: audited accounts")
deck.chart_slide("Revenue by segment", "stacked_column", seg_df, number_format="#,##0", data_labels=True)

s = deck.add_slide("two_content", "Mix and margins")   # fills left placeholder, then right
s.chart("stacked_column", seg_df)
s.chart("line", margin_df, number_format="0.0%")

s = deck.add_slide("title_only", "EBITDA bridge")
s.waterfall(["FY25", "Price", "Volume", "Costs", "FY26"], [86.4, 14.6, 9.8, -14.5, None],
            area=deck.body_rect)

deck.save("out/results.pptx")
```

See `examples/build_sample_deck.py` for a full example (`python examples/build_sample_deck.py templates/official.potx`).

## Layouts

`deck.add_slide(layout)` accepts a layout **name** (case-insensitive), a **logical name**
(`title`, `section`, `content`, `two_content`, `comparison`, `title_only`, `blank`,
`picture`, `closing`) that is matched against common layout names, a **substring**, or
an **index**. If your template uses unusual names, map them once with `layout_map=`.

## Objects (methods on the slide returned by `add_slide`)

| Method | What it adds |
|---|---|
| `title(text)` / `subtitle(text)` | Fills the title / subtitle placeholders |
| `bullets(items, size=None)` | Bullets with levels (nested lists or `(text, level)`), `**bold**` markup. In a text placeholder it uses the template's own bullet styles |
| `table(df_or_rows, number_format=, col_formats=, negatives="parens", total_rows=, bold_rows=, highlight_rows=, col_widths=, style_id=)` | Formatted financial table: right-aligned numbers, `(1,234)` negatives, bold total rows with a rule above. It uses the theme's table style |
| `chart(kind, data, number_format=, data_labels=, legend=, title=, colors=, show_percent=)` | Native, editable chart: `column`, `stacked_column`, `stacked_column_100`, `bar`, `stacked_bar`, `stacked_bar_100`, `line`, `line_plain`, `area`, `stacked_area`, `pie`, `doughnut` |
| `waterfall(labels, values, totals=(0, -1))` | Bridge / walk chart (EBITDA bridge, revenue walk). `None` at a total position = computed |
| `kpis(items, style="outline"\|"solid")` | Row of KPI tiles with value, label and a coloured ▲/▼ delta. Returns `(shapes, remaining_rect)` |
| `callout(text)` | Highlighted key-message ("so what") box |
| `image(path, fit="contain")` | Picture. In a picture placeholder it is cropped to fill; elsewhere the aspect ratio is kept |
| `text(text, area, size=, bold=, color=, align=)` | Free text box |
| `source(text)` | Small source / footnote line under the body area |
| `notes(text)` | Speaker notes |
| `split(n, "h"\|"v")` | Splits a content area into columns or rows to place several objects |

### Where objects go (`area=`)

* omitted: the next unused content placeholder of the layout, or the template's main body area if none is left
* `int`: a specific placeholder `idx` (from `inspect`)
* `Rect`: e.g. `deck.body_rect`, results of `s.split(...)`, or `fs_pptx.rect_in(l, t, w, h)` in inches
* `(left, top, width, height)` tuple in inches

### Colours

Everything defaults to **theme colours** (`ACCENT_1`, `TEXT_1`, ...), so a different
template restyles the output automatically. Override with `Palette`:

```python
from fs_pptx import Deck, Palette
deck = Deck("templates/official.potx", palette=Palette(primary="ACCENT_2", positive="#007A33", negative="#DA291C"))
```

On save, any placeholders left empty ("Click to add text") are removed. Pass
`remove_empty_placeholders=False` to keep them.

## Tests

```bash
python -m pytest -q
```
