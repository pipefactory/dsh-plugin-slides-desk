"""Build tests/fixtures/roundtrip.pptx: four pages that cover the E2E cases.

Page 1: a text page to edit; carries notes paragraphs (one empty, one with a
        soft break).
Page 2: a hidden text page (to prove the hidden flag survives the round trip);
        carries a notes paragraph.
Page 3: a native table page; carries no notes (no notes block on the page).
Page 4: a chart page (a graphic frame the HTML cannot express, so it imports as
        `frozen` and export must refuse it unless allowLossy is set); carries a
        notes paragraph.

Run with: python tests/fixtures/make_fixture.py
"""

from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

OUT = Path(__file__).with_name("roundtrip.pptx")


def text_box(slide, title: str, body: str):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(0.5), Inches(8.0), Inches(2.0))
    frame = box.text_frame
    frame.text = title
    paragraph = frame.add_paragraph()
    paragraph.text = body
    return box


def add_notes(slide, *paragraphs: str) -> None:
    """Add notes paragraphs; a newline inside one becomes a soft line break."""
    frame = slide.notes_slide.notes_text_frame
    for index, text in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        lines = text.split("\n")
        paragraph.text = lines[0]
        for line in lines[1:]:
            paragraph.add_line_break()
            paragraph.add_run().text = line


def main() -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    page_one = prs.slides.add_slide(blank)
    text_box(page_one, "Original title", "First bullet")
    add_notes(
        page_one,
        "第一条备注：这一页的文案可以改。",
        "",
        "第二条备注：软换行前\n软换行后",
    )

    backup = prs.slides.add_slide(blank)
    text_box(backup, "Backup slide", "Hidden in the source deck")
    add_notes(backup, "隐藏页的备注也要保留。")
    backup._element.set("show", "0")

    table_slide = prs.slides.add_slide(blank)
    table = table_slide.shapes.add_table(2, 2, Inches(0.6), Inches(0.6), Inches(8.0), Inches(2.0))
    table.table.cell(0, 0).text = "Name"
    table.table.cell(0, 1).text = "Value"
    table.table.cell(1, 0).text = "Alpha"
    table.table.cell(1, 1).text = "42"

    chart_slide = prs.slides.add_slide(blank)
    add_notes(chart_slide, "图表页的备注在 allowLossy 重建后仍然写回。")
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2"]
    chart_data.add_series("Revenue", (1.0, 2.0))
    chart_slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.6),
        Inches(0.6),
        Inches(8.0),
        Inches(5.0),
        chart_data,
    )

    prs.save(OUT)
    print(f"wrote {OUT}")


if __name__ == "__main__":
    main()
