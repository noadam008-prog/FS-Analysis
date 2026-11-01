"""Build a sample financial-analysis deck from a template.

    python examples/build_sample_deck.py                              # python-pptx default template
    python examples/build_sample_deck.py templates/official.potx out/sample.pptx
"""

import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from fs_pptx import Deck, Rect  # noqa: E402
from pptx.util import Inches  # noqa: E402

template = sys.argv[1] if len(sys.argv) > 1 else None
output = sys.argv[2] if len(sys.argv) > 2 else "out/sample_deck.pptx"

deck = Deck(template, footer_text="Confidential – for internal use", slide_numbers=True)

# 1. Cover + agenda + section divider -----------------------------------------
deck.title_slide("FY2026 Financial Statement Analysis", "Board pack · November 2026")
deck.bullet_slide(
    "Agenda",
    ["Highlights", "Income statement", ["Revenue by segment", "Margin bridge"], "Balance sheet", "Outlook"],
)
deck.section("Highlights", "Key figures for the year")

# 2. KPI tiles + takeaway -------------------------------------------------------
s = deck.add_slide("title_only", "FY2026 at a glance")
_, rest = s.kpis(
    [
        ("Revenue", "$412m", "+8.4%"),
        ("EBITDA", "$96m", "+11.2%"),
        ("EBITDA margin", "23.3%", "+0.6pp"),
        ("Net debt / EBITDA", "1.4x", "-0.3x", True),
    ],
    area=deck.body_rect,
)
s.callout("**So what:** margin expansion driven by pricing and procurement savings; leverage back within target range.", area=Rect(rest.left, rest.top, rest.width, Inches(1.0)))

# 3. Income statement table ----------------------------------------------------
pl = pd.DataFrame(
    {
        "FY2024": [352.1, -211.3, 140.8, -62.0, 78.8, -18.1, 60.7],
        "FY2025": [380.2, -226.5, 153.7, -67.3, 86.4, -19.2, 67.2],
        "FY2026": [412.3, -243.9, 168.4, -72.1, 96.3, -20.4, 75.9],
    },
    index=pd.Index(["Revenue", "COGS", "Gross profit", "Opex", "EBITDA", "D&A", "EBIT"], name="$m"),
)
pl["YoY %"] = pl["FY2026"] / pl["FY2025"] - 1
deck.table_slide(
    "Income statement",
    pl,
    number_format="{:,.1f}",
    col_formats={"YoY %": "{:.1%}"},
    total_rows=[2, 4, 6],
    source="Source: audited financial statements; management accounts",
)

# 4. Charts: two charts side by side -----------------------------------------
s = deck.add_slide("two_content", "Revenue mix and margin trend")
seg = pd.DataFrame(
    {"Retail": [180, 192, 205], "Commercial": [120, 131, 142], "Online": [52, 57, 65]},
    index=["FY2024", "FY2025", "FY2026"],
)
s.chart("stacked_column", seg, number_format="#,##0", data_labels=True, title="Revenue by segment ($m)")
margin = pd.DataFrame({"Gross margin": [0.40, 0.404, 0.408], "EBITDA margin": [0.224, 0.227, 0.233]}, index=seg.index)
s.chart("line", margin, number_format="0.0%", data_labels=True, title="Margins")
s.source("Segment data per management reporting")

# 5. Waterfall -----------------------------------------------------------------
s = deck.add_slide("title_only", "EBITDA bridge FY2025 → FY2026 ($m)")
s.waterfall(
    ["FY2025", "Volume", "Price", "COGS inflation", "Procurement", "Opex", "FY2026"],
    [86.4, 9.8, 14.6, -12.1, 4.4, -6.8, None],
    area=deck.body_rect,
    number_format="#,##0.0",
)

# 6. Pie + bullets via split ----------------------------------------------------
s = deck.add_slide("title_only", "Balance sheet: asset composition")
left, right = s.split(2, area=deck.body_rect)
s.chart("doughnut", [210, 95, 64, 41], area=left, categories=["PP&E", "Receivables", "Inventory", "Cash"], show_percent=True)
s.bullets(
    ["Total assets **$410m** (+6%)", "Working capital days down 4", ["Receivables 54 → 51 days", "Inventory 61 → 60 days"], "Capex 4.1% of revenue"],
    area=right,
    size=16,
)
s.notes("Speaker notes: highlight working-capital improvement.")

deck.section("Outlook")
print("Wrote", deck.save(output))
