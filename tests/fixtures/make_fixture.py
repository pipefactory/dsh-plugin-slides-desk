"""Build tests/fixtures/roundtrip.pptx: four pages that cover the E2E cases.

Page 1: a text page to edit.
Page 2: a hidden text page (to prove the hidden flag survives the round trip).
Page 3: a native table page.
Page 4: a chart page (a graphic frame the HTML cannot express, so it imports as
        `frozen` and export must refuse it unless allowLossy is set).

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


def main() -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    text_box(prs.slides.add_slide(blank), "Original title", "First bullet")

    backup = prs.slides.add_slide(blank)
    text_box(backup, "Backup slide", "Hidden in the source deck")
    backup._element.set("show", "0")

    table_slide = prs.slides.add_slide(blank)
    table = table_slide.shapes.add_table(2, 2, Inches(0.6), Inches(0.6), Inches(8.0), Inches(2.0))
    table.table.cell(0, 0).text = "Name"
    table.table.cell(0, 1).text = "Value"
    table.table.cell(1, 0).text = "Alpha"
    table.table.cell(1, 1).text = "42"

    chart_slide = prs.slides.add_slide(blank)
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
