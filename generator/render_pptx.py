"""Fill a PowerPoint template with one record, then add charts, tables and captions."""
from pptx import Presentation
from pptx.util import Inches, Pt

from charts import render_chart
from render_docx import fill

BODY_FONT_PT = 18
PICTURE_LEFT_IN = 5.2
PICTURE_WIDTH_IN = 4.3
CHART_SIZE_IN = (4.3, 3.0)
TABLE_TOP_IN = 4.2


def fill_frame(frame, values):
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            if "{{" in run.text:
                run.text = fill(run.text, values)


def body_shape(slide):
    return next((s for s in slide.placeholders if s.placeholder_format.idx == 1), None)


def add_caption(slide, text, top_in):
    box = slide.shapes.add_textbox(Inches(PICTURE_LEFT_IN), Inches(top_in), Inches(PICTURE_WIDTH_IN), Inches(0.5))
    box.name = "Caption"
    box.text_frame.word_wrap = True
    box.text_frame.text = text
    box.text_frame.paragraphs[0].runs[0].font.size = Pt(10)


def add_chart(slide, png, alt, caption, body):
    if body is not None:
        body.width = Inches(4.5)
    picture = slide.shapes.add_picture(str(png), Inches(PICTURE_LEFT_IN), Inches(1.9), width=Inches(PICTURE_WIDTH_IN))
    picture._element.nvPicPr.cNvPr.set("descr", alt)
    add_caption(slide, caption, 5.0)


def add_table(slide, headers, rows, body):
    if body is not None:
        body.height = Inches(2.2)
    grid = [headers] + rows
    shape = slide.shapes.add_table(len(grid), len(headers), Inches(0.5), Inches(TABLE_TOP_IN),
                                   Inches(9.0), Inches(0.35 * len(grid)))
    for r, row in enumerate(grid):
        for c, value in enumerate(row):
            cell = shape.table.cell(r, c)
            cell.text = value
            cell.text_frame.paragraphs[0].runs[0].font.size = Pt(12)


def render_pptx(template, record, workdir):
    """Return a filled Presentation for one record. Charts are written to workdir."""
    values = record["values"]
    pngs = {key: render_chart(spec, workdir / f"{key}.png", *CHART_SIZE_IN)
            for key, spec in record["charts"].items()}
    prs = Presentation(template)
    for index, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.has_text_frame:
                fill_frame(shape.text_frame, values)
        fill_frame(slide.notes_slide.notes_text_frame, values)
        body = body_shape(slide) if index > 1 else None
        if body is not None:
            for paragraph in body.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(BODY_FONT_PT)
        for op in record["slides"].get(index, []):
            if op[0] == "pic":
                add_chart(slide, pngs[op[1]], record["charts"][op[1]]["alt"], op[2], body)
            elif op[0] == "table":
                add_table(slide, op[1], op[2], body)
    prs.core_properties.title = values["document_title"]
    prs.core_properties.author = record["author"]
    return prs
