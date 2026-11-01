import io
import zipfile

import pandas as pd
import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from fs_pptx import Deck, Palette, format_value, open_template
from fs_pptx.__main__ import main as cli

TEMPLATE_CT = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PRES_CT = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


@pytest.fixture
def potx(tmp_path):
    """A .potx 'official template' with a custom accent colour and 2 sample slides."""
    prs = Presentation()
    for i in range(2):
        prs.slides.add_slide(prs.slide_layouts[1]).shapes.title.text = f"Sample {i}"
    buf = io.BytesIO()
    prs.save(buf)
    out = tmp_path / "official.potx"
    with zipfile.ZipFile(buf) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(PRES_CT, TEMPLATE_CT)
            if item.filename.startswith("ppt/theme/theme1"):
                data = data.replace(b'<a:accent1><a:srgbClr val="4F81BD"/>', b'<a:accent1><a:srgbClr val="86BC25"/>')
            zout.writestr(item, data)
    return out


def reopen(path):
    return Presentation(str(path))


def test_open_potx_and_strip_sample_slides(potx):
    assert len(open_template(potx).slides) == 2
    deck = Deck(potx)
    assert len(deck.prs.slides) == 0
    assert "Title and Content" in deck.layout_names
    assert len(Deck(potx, keep_existing_slides=True).prs.slides) == 2


def test_theme_is_preserved(potx, tmp_path):
    deck = Deck(potx)
    deck.title_slide("Hello")
    out = deck.save(tmp_path / "o.pptx")
    with zipfile.ZipFile(out) as z:
        theme = next(n for n in z.namelist() if n.startswith("ppt/theme/theme"))
        assert b"86BC25" in z.read(theme)


def test_layout_lookup():
    deck = Deck(layout_map={"divider": "Section Header"})
    assert deck.layout("content").name == "Title and Content"
    assert deck.layout("TITLE SLIDE").name == "Title Slide"
    assert deck.layout("divider").name == "Section Header"
    assert deck.layout("two").name == "Two Content"  # substring
    assert deck.layout(5).name == "Title Only"
    with pytest.raises(KeyError, match="Available layouts"):
        deck.layout("does not exist")


def test_title_subtitle_bullets_fill_placeholders(tmp_path):
    deck = Deck()
    deck.title_slide("Cover", "Sub")
    deck.bullet_slide("Agenda", ["One", ["One-a", "One-b"], ("Two", 0), "**Bold** three"])
    out = deck.save(tmp_path / "o.pptx")

    s1, s2 = reopen(out).slides
    assert s1.shapes.title.text == "Cover"
    assert s1.placeholders[1].text_frame.text == "Sub"
    body = s2.placeholders[1].text_frame
    assert [p.text for p in body.paragraphs] == ["One", "One-a", "One-b", "Two", "Bold three"]
    assert [p.level for p in body.paragraphs] == [0, 1, 1, 0, 0]
    assert body.paragraphs[4].runs[0].font.bold is True


def test_table_from_dataframe(tmp_path):
    df = pd.DataFrame({"FY25": [100.0, -40.0, 60.0], "Growth": [0.1, 0.05, 0.2]}, index=pd.Index(["Rev", "Cost", "GP"], name="$m"))
    deck = Deck()
    deck.table_slide("P&L", df, number_format="{:,.1f}", col_formats={"Growth": "{:.0%}"}, total_rows=[-1], source="Source: x")
    out = deck.save(tmp_path / "o.pptx")

    slide = reopen(out).slides[0]
    frame = next(s for s in slide.shapes if s.has_table)
    tbl = frame.table
    assert [c.text for c in tbl.rows[0].cells] == ["$m", "FY25", "Growth"]
    assert [c.text for c in tbl.rows[2].cells] == ["Cost", "(40.0)", "5%"]
    assert tbl.cell(3, 1).text_frame.paragraphs[0].runs[0].font.bold is True
    assert tbl.cell(3, 1)._tc.tcPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}lnT") is not None
    # The table took over the content placeholder: no empty body placeholder left.
    assert not any(p.placeholder_format.type == PP_PLACEHOLDER.OBJECT for p in slide.placeholders)
    assert any("Source: x" in s.text_frame.text for s in slide.shapes if s.has_text_frame)


def test_charts_and_two_content(tmp_path):
    deck = Deck()
    s = deck.add_slide("two_content", "Charts")
    data = pd.DataFrame({"A": [1, 2], "B": [3, 4]}, index=["2025", "2026"])
    s.chart("stacked_column", data, number_format="#,##0", data_labels=True)
    s.chart("pie", [3, 1], categories=["x", "y"], show_percent=True)
    out = deck.save(tmp_path / "o.pptx")

    charts = [sh for sh in reopen(out).slides[0].shapes if sh.has_chart]
    assert len(charts) == 2
    assert charts[0].left < charts[1].left  # filled left then right placeholder
    assert len(charts[0].chart.plots[0].series) == 2
    with pytest.raises(ValueError):
        s.chart("radar3d", [1], categories=["a"])


def test_waterfall_math(tmp_path):
    deck = Deck()
    s = deck.add_slide("title_only", "Bridge")
    chart = s.waterfall(["Start", "Up", "Down", "End"], [100, 30, -50, None])
    base, up, down, total = (list(ser.values) for ser in chart.plots[0].series)
    assert base == [0, 100, 80, 0]
    assert up == [0, 30, 0, 0]
    assert down == [0, 0, 50, 0]
    assert total == [100, 0, 0, 80]
    deck.save(tmp_path / "o.pptx")


def test_kpis_callout_image_split_notes(tmp_path):
    from PIL import Image

    img = tmp_path / "logo.png"
    Image.new("RGB", (400, 100), "red").save(img)

    deck = Deck(palette=Palette(primary="#0A3D62"))
    s = deck.add_slide("title_only", "Dashboard")
    tiles, rest = s.kpis([("Revenue", "$1m", "+5%"), {"label": "Churn", "value": "3%", "delta": "+1pp", "good": False}], area=deck.body_rect)
    assert len(tiles) == 2 and rest.top > tiles[0].top
    left, right = s.split(2, area=rest)
    s.image(img, area=left)
    s.callout("Key message", area=right)
    s.notes("notes here")
    out = deck.save(tmp_path / "o.pptx")

    slide = reopen(out).slides[0]
    pics = [sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pics) == 1 and abs(pics[0].width / pics[0].height - 4) < 0.01  # aspect kept
    assert slide.notes_slide.notes_text_frame.text == "notes here"
    texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
    assert any("▼ +1pp" in t for t in texts)


def test_footer_and_slide_numbers(tmp_path):
    deck = Deck(footer_text="Confidential", slide_numbers=True)
    deck.bullet_slide("x", ["a"])
    out = deck.save(tmp_path / "o.pptx")
    types = {p.placeholder_format.type for p in reopen(out).slides[0].placeholders}
    assert PP_PLACEHOLDER.FOOTER in types and PP_PLACEHOLDER.SLIDE_NUMBER in types


def test_empty_placeholders_removed(tmp_path):
    deck = Deck()
    deck.add_slide("two_content", "Only title")
    out = deck.save(tmp_path / "o.pptx")
    assert [p.placeholder_format.idx for p in reopen(out).slides[0].placeholders] == [0]


def test_format_value():
    assert format_value(-1234.5, "{:,.1f}", "parens") == "(1,234.5)"
    assert format_value(0.123, "{:.1%}") == "12.3%"
    assert format_value(None) == "–"
    assert format_value("text") == "text"
    assert format_value(float("nan")) == "–"


def test_cli(potx, tmp_path, capsys):
    assert cli(["inspect", str(potx)]) == 0
    assert "Title and Content" in capsys.readouterr().out
    out = tmp_path / "guide.pptx"
    assert cli(["guide", str(potx), str(out)]) == 0
    assert len(reopen(out).slides) == 11
