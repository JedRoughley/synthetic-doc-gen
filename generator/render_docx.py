"""Fill a Word template with one record, then add the extra content, tables and charts."""
import re

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor

from charts import render_chart

PLACEHOLDER = re.compile(r"\{\{(\w+)\}\}")
HEADER_FILL = "1F4E78"
CHART_SIZE_IN = (6.0, 3.0)
PICTURE_WIDTH_IN = 5.8


def fill(text, values):
    return PLACEHOLDER.sub(lambda match: values[match.group(1)], text)


def all_paragraphs(doc):
    yield from doc.paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
    for section in doc.sections:
        for part in (section.header, section.footer):
            yield from part.paragraphs


def fill_runs(paragraph, values):
    """Replace placeholders run by run, so the page-number field in the footer survives."""
    for run in paragraph.runs:
        if "{{" in run.text:
            run.text = fill(run.text, values)


def add_picture(paragraph, png, alt):
    run = paragraph.add_run()
    run.add_picture(str(png), width=Inches(PICTURE_WIDTH_IN))
    run._r.xpath(".//wp:docPr")[0].set("descr", alt)


def new_paragraph(doc, anchor, text="", style=None):
    """Insert a paragraph before anchor, or at the end of the body when anchor is None."""
    if anchor is None:
        return doc.add_paragraph(text, style=style)
    return anchor.insert_paragraph_before(text, style=style)


def shade(cell, fill):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shading)


def new_table(doc, anchor, headers, rows):
    """A table styled like the template tables: shaded header row, repeated across page breaks."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for r, row in enumerate([headers] + rows):
        for c, value in enumerate(row):
            table.cell(r, c).text = value
    for cell in table.rows[0].cells:
        shade(cell, HEADER_FILL)
        run = cell.paragraphs[0].runs[0]
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    if anchor is not None:
        anchor._p.addprevious(table._tbl)
    return table


def apply_extras(doc, extras, charts, pngs):
    headings = [p for p in doc.paragraphs if p.style.name == "Heading 1"]
    for title, ops in extras.items():
        index = next((i for i, h in enumerate(headings) if h.text == title), None)
        if index is None:
            raise KeyError(f"No heading named {title!r} in the template")
        anchor = headings[index + 1] if index + 1 < len(headings) else None
        for op in ops:
            kind = op[0]
            if kind == "p":
                new_paragraph(doc, anchor, op[1])
            elif kind == "caption":
                new_paragraph(doc, anchor, op[1], style="Caption")
            elif kind == "table":
                new_table(doc, anchor, op[1], op[2])
            elif kind == "fig":
                picture = new_paragraph(doc, anchor)
                add_picture(picture, pngs[op[1]], charts[op[1]]["alt"])
                new_paragraph(doc, anchor, op[2], style="Caption")


def render_docx(template, record, workdir):
    """Return a filled Document for one record. Charts are written to workdir."""
    values = record["values"]
    pngs = {key: render_chart(spec, workdir / f"{key}.png", *CHART_SIZE_IN)
            for key, spec in record["charts"].items()}
    doc = Document(template)
    for paragraph in all_paragraphs(doc):
        if paragraph.text.strip() == "{{figure_1_image}}":
            paragraph.runs[0].text = ""
            add_picture(paragraph, pngs["chart_1"], record["charts"]["chart_1"]["alt"])
        else:
            fill_runs(paragraph, values)
    apply_extras(doc, record["extras"], record["charts"], pngs)
    doc.core_properties.title = values["document_title"]
    doc.core_properties.author = record["author"]
    return doc
