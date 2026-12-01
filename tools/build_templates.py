"""Build the sample business templates and the TIDP workbook for doc_gen.

Run from the doc_gen folder:

    python tools/build_templates.py

Each run overwrites the outputs, so change this script rather than the files it writes.
Placeholders take the form {{field_name}}. Field types are inferred from the field name.
"""
import re
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, RGBColor
from docx.shared import Pt as WordPt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pptx import Presentation
from pptx.dml.color import RGBColor as SlideColour
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
COMPANY = "Example Co."
AUTHOR = f"{COMPANY} Document Templates"
TEMPLATE_VERSION = "1.1"
TIDP_ISSUED = "2026-12-01"
ALL_TESTS = [f"T{number:02d}" for number in range(1, 26)]
PLACEHOLDER = re.compile(r"\{\{(\w+)\}\}")
CURRENCY_PREFIXES = ("budget_", "revenue_", "annual_value", "contract_value")
AREAS = ("scope", "schedule", "budget", "quality", "resourcing")

# Brand. Change these to restyle every template and the TIDP header.
BRAND_PRIMARY = "1F4E78"
BRAND_ACCENT = "2A9D8F"
BRAND_TINT = "DCE6F1"
BRAND_BAND = "F3F7FB"
TEXT_COLOUR = "262626"
MUTED_COLOUR = "6B7280"
RULE_COLOUR = "BFBFBF"
FONT = "Calibri"
CLASSIFICATION_COLOURS = {
    "PUBLIC": "2E7D32",
    "INTERNAL": "1F4E78",
    "CONFIDENTIAL": "C55A11",
    "RESTRICTED": "C00000",
}
THEME_FONT_ATTRIBUTES = ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme")
PARAGRAPH_AFTER_SHADING = ("w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr")
CELL_AFTER_SHADING = ("w:noWrap", "w:tcMar", "w:vAlign", "w:hideMark")
WIDE_SLIDE_WIDTH = 12192000
SLIDE_MARGIN = Inches(0.6)
CONTENT_WIDTH = WIDE_SLIDE_WIDTH - 2 * SLIDE_MARGIN
COVER_LEFT = Inches(0.9)
SLIDE_NUMBER_FIELD_ID = "{5C1D2F3A-7B8C-4D9E-8F01-2A3B4C5D6E7F}"
TIDP_COLUMNS = [
    "Doc ID", "Document name", "Business unit", "Document type", "Template file", "Output format",
    "Output filename pattern", "Max file size (MB)", "Audience", "Owner role",
    "Recipient roles", "Frequency", "Due rule", "Classification", "Contains PII",
    "Distribution / handling", "Retention period",
    "Required sections / slides", "Applicable test IDs", "Template version", "Status",
]
ABOUT_ROWS = [
    ["Item", "Detail"],
    ["Title", "Task Information Delivery Plan (TIDP)"],
    ["Company", f"{COMPANY} (fictional sample company)"],
    ["Issued", TIDP_ISSUED],
    ["Template version", TEMPLATE_VERSION],
    ["Placeholder convention", "{{field_name}} in templates. Field types in the Field Dictionary are inferred from field names by tools/build_templates.py."],
    ["Classification: Public", "May be shared outside Example Co. without restriction."],
    ["Classification: Internal", "Example Co. staff and approved contractors only."],
    ["Classification: Confidential", "Named recipients only. Do not forward outside the named recipients."],
    ["Classification: Restricted", "Personal or highly sensitive data. HR or named recipients only. Access should be logged."],
    ["Sample data rule", "All sample data must use reserved fake patterns (example.com addresses, 555 phone numbers, invented names)."],
]


def ph(name):
    """Return the placeholder token for a field name."""
    return "{{" + name + "}}"


def field_type(name):
    if name.endswith("_pct"):
        return "percent"
    if name.endswith(("_date", "_due")) or name in ("period_start", "period_end"):
        return "date"
    if name.endswith(("_count", "_score")):
        return "integer"
    if name.startswith(CURRENCY_PREFIXES):
        return "currency"
    return "text"


def set_properties(props, template_id, template_name):
    props.title = template_name
    props.subject = f"Template {template_id}"
    props.identifier = template_id
    props.version = TEMPLATE_VERSION
    props.author = AUTHOR
    props.last_modified_by = AUTHOR
    props.language = "en-GB"


def add_page_number(paragraph):
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "1"
    run.append(text)
    field.append(run)
    paragraph._p.append(field)


def clear_theme_fonts(fonts):
    for attribute in THEME_FONT_ATTRIBUTES:
        fonts.attrib.pop(qn(attribute), None)


def style_text(style, size, colour, bold=False):
    style.font.name = FONT
    style.font.size = WordPt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string(colour)
    clear_theme_fonts(style.element.rPr.rFonts)


def style_document(doc):
    for fonts in doc.styles.element.xpath("./w:docDefaults/w:rPrDefault/w:rPr/w:rFonts"):
        clear_theme_fonts(fonts)
        fonts.set(qn("w:ascii"), FONT)
        fonts.set(qn("w:hAnsi"), FONT)
    normal = doc.styles["Normal"]
    style_text(normal, 10.5, TEXT_COLOUR)
    normal.paragraph_format.space_after = WordPt(6)
    normal.paragraph_format.line_spacing = 1.15
    language = OxmlElement("w:lang")
    language.set(qn("w:val"), "en-GB")
    normal.element.get_or_add_rPr().append(language)
    title = doc.styles["Title"]
    style_text(title, 26, BRAND_PRIMARY, bold=True)
    for border in title.element.xpath("./w:pPr/w:pBdr"):
        border.getparent().remove(border)
    heading = doc.styles["Heading 1"]
    style_text(heading, 14, BRAND_PRIMARY, bold=True)
    heading.paragraph_format.space_before = WordPt(18)
    heading.paragraph_format.space_after = WordPt(6)
    for name in ("Header", "Footer"):
        style_text(doc.styles[name], 9, MUTED_COLOUR)
        doc.styles[name].paragraph_format.tab_stops.clear_all()


def add_run(paragraph, text, size=None, bold=False, colour=None, caps=False):
    run = paragraph.add_run(text)
    run.font.bold = bold
    run.font.all_caps = caps
    if size:
        run.font.size = WordPt(size)
    if colour:
        run.font.color.rgb = RGBColor.from_string(colour)
    return run


def add_paragraph_border(paragraph, edge, colour, size=6):
    borders = OxmlElement("w:pBdr")
    border = OxmlElement(f"w:{edge}")
    border.set(qn("w:val"), "single")
    border.set(qn("w:sz"), str(size))
    border.set(qn("w:space"), "4")
    border.set(qn("w:color"), colour)
    borders.append(border)
    paragraph._p.get_or_add_pPr().insert_element_before(
        borders, "w:shd", "w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr")


def add_shading(properties, fill, successors):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    properties.insert_element_before(shading, *successors)


def set_table_borders(table, colour):
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "4")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), colour)
        borders.append(border)
    table._tbl.tblPr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription")


def write_cell(cell, text, bold=False, colour=TEXT_COLOUR):
    cell.text = text
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = WordPt(3)
    paragraph.paragraph_format.space_after = WordPt(3)
    run = paragraph.runs[0]
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(colour)


def new_docx(template_id, template_name, classification, cover_rows):
    doc = Document()
    set_properties(doc.core_properties, template_id, template_name)
    style_document(doc)
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(25)
    section.bottom_margin = Mm(22)
    section.left_margin = Mm(22)
    section.right_margin = Mm(22)
    section.header_distance = Mm(10)
    section.footer_distance = Mm(10)
    text_width = section.page_width - section.left_margin - section.right_margin
    header = section.header.paragraphs[0]
    header.paragraph_format.tab_stops.add_tab_stop(text_width, WD_TAB_ALIGNMENT.RIGHT)
    add_run(header, COMPANY, size=9, bold=True, colour=BRAND_PRIMARY, caps=True)
    add_run(header, "\t")
    add_run(header, classification, bold=True, colour=CLASSIFICATION_COLOURS[classification])
    add_paragraph_border(header, "bottom", RULE_COLOUR)
    footer = section.footer.paragraphs[0]
    footer.paragraph_format.tab_stops.add_tab_stop(text_width, WD_TAB_ALIGNMENT.RIGHT)
    footer.add_run(f"{ph('document_reference')}  |  Version {ph('version')}\tPage ")
    add_page_number(footer)
    add_paragraph_border(footer, "top", RULE_COLOUR)
    banner = doc.add_paragraph()
    banner.paragraph_format.space_after = WordPt(0)
    add_run(banner, f"  {COMPANY}  ", size=14, bold=True, colour="FFFFFF", caps=True)
    add_shading(banner._p.get_or_add_pPr(), BRAND_PRIMARY, PARAGRAPH_AFTER_SHADING)
    title = doc.add_heading(ph("document_title"), level=0)
    title.paragraph_format.space_before = WordPt(28)
    title.paragraph_format.space_after = WordPt(12)
    add_paragraph_border(title, "bottom", BRAND_ACCENT, size=18)
    label_width = Mm(48)
    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    set_table_borders(table, RULE_COLOUR)
    table.columns[0].width = label_width
    table.columns[1].width = text_width - label_width
    header = table.add_row().cells
    write_cell(header[0], "Field", bold=True, colour=BRAND_PRIMARY)
    write_cell(header[1], "Value", bold=True, colour=BRAND_PRIMARY)
    for label, value in cover_rows:
        cells = table.add_row().cells
        write_cell(cells[0], label, bold=True, colour=BRAND_PRIMARY)
        add_shading(cells[0]._tc.get_or_add_tcPr(), BRAND_TINT, CELL_AFTER_SHADING)
        write_cell(cells[1], value)
        cells[0].width = label_width
        cells[1].width = text_width - label_width
    return doc


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    set_table_borders(table, RULE_COLOUR)
    header_row = table.rows[0]
    header_row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for cell, header in zip(header_row.cells, headers):
        write_cell(cell, header, bold=True, colour="FFFFFF")
        add_shading(cell._tc.get_or_add_tcPr(), BRAND_PRIMARY, CELL_AFTER_SHADING)
    for number, row in enumerate(rows):
        for cell, value in zip(table.add_row().cells, row):
            write_cell(cell, value)
            if number % 2:
                add_shading(cell._tc.get_or_add_tcPr(), BRAND_BAND, CELL_AFTER_SHADING)


def style_run(run, size, colour, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = SlideColour.from_string(colour)


def add_styled_run(paragraph, text, size, colour, bold=False, caps=False):
    run = paragraph.add_run()
    run.text = text
    style_run(run, size, colour, bold)
    if caps:
        run._r.get_or_add_rPr().set("cap", "all")
    return run


def fill_text(shape, text, size, colour, bold=False):
    frame = shape.text_frame
    frame.text = text
    for paragraph in frame.paragraphs:
        paragraph.alignment = PP_ALIGN.LEFT
        for run in paragraph.runs:
            style_run(run, size, colour, bold)


def place(shape, left, top, width, height):
    shape.left, shape.top, shape.width, shape.height = left, top, width, height


def add_rectangle(slide, left, top, width, height, colour):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = SlideColour.from_string(colour)
    shape.line.fill.background()
    shape.shadow.inherit = False


def append_slide_number(paragraph, number, colour):
    field = OxmlElement("a:fld")
    field.set("id", SLIDE_NUMBER_FIELD_ID)
    field.set("type", "slidenum")
    properties = OxmlElement("a:rPr")
    properties.set("lang", "en-GB")
    properties.set("sz", "1000")
    colour_element = OxmlElement("a:srgbClr")
    colour_element.set("val", colour)
    fill = OxmlElement("a:solidFill")
    fill.append(colour_element)
    properties.append(fill)
    text = OxmlElement("a:t")
    text.text = str(number)
    field.append(properties)
    field.append(text)
    paragraph._p.append(field)


def new_pptx(template_id, template_name):
    prs = Presentation()
    factor = WIDE_SLIDE_WIDTH / prs.slide_width
    prs.slide_width = WIDE_SLIDE_WIDTH
    for part in (prs.slide_master, *prs.slide_layouts):
        for shape in part.shapes:
            if shape._element.spPr.xfrm is not None:
                shape.left = int(shape.left * factor)
                shape.width = int(shape.width * factor)
    set_properties(prs.core_properties, template_id, template_name)
    return prs


def add_footer(slide, classification, number, on_dark=False):
    if on_dark:
        brand, muted, label = "FFFFFF", BRAND_TINT, "FFFFFF"
    else:
        brand, muted, label = BRAND_PRIMARY, MUTED_COLOUR, CLASSIFICATION_COLOURS[classification]
    box = slide.shapes.add_textbox(SLIDE_MARGIN, Inches(6.9), CONTENT_WIDTH - Inches(1), Inches(0.35))
    box.text_frame.word_wrap = True
    paragraph = box.text_frame.paragraphs[0]
    add_styled_run(paragraph, COMPANY, 10, brand, bold=True, caps=True)
    add_styled_run(paragraph, "  |  ", 10, muted)
    add_styled_run(paragraph, classification, 10, label, bold=True)
    add_styled_run(paragraph, "  |  " + ph("document_reference"), 10, muted)
    number_box = slide.shapes.add_textbox(SLIDE_MARGIN + CONTENT_WIDTH - Inches(1), Inches(6.9), Inches(1), Inches(0.35))
    number_box.text_frame.word_wrap = True
    number_paragraph = number_box.text_frame.paragraphs[0]
    number_paragraph.alignment = PP_ALIGN.RIGHT
    append_slide_number(number_paragraph, number, muted)


def add_title_slide(prs, classification, title, subtitle, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = SlideColour.from_string(BRAND_PRIMARY)
    wordmark = slide.shapes.add_textbox(COVER_LEFT, Inches(0.7), Inches(6), Inches(0.5))
    wordmark.text_frame.word_wrap = True
    add_styled_run(wordmark.text_frame.paragraphs[0], COMPANY, 18, "FFFFFF", bold=True, caps=True)
    title_shape = slide.shapes.title
    place(title_shape, COVER_LEFT, Inches(2.2), Inches(11.5), Inches(1.8))
    title_shape.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    fill_text(title_shape, title, 40, "FFFFFF", bold=True)
    add_rectangle(slide, COVER_LEFT, Inches(4.2), Inches(1.4), Inches(0.07), BRAND_ACCENT)
    subtitle_shape = slide.placeholders[1]
    place(subtitle_shape, COVER_LEFT, Inches(4.45), Inches(11.5), Inches(0.9))
    fill_text(subtitle_shape, subtitle, 20, BRAND_TINT)
    add_footer(slide, classification, len(prs.slides), on_dark=True)
    slide.notes_slide.notes_text_frame.text = notes


def add_bullet_slide(prs, classification, title, bullets, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    add_rectangle(slide, 0, 0, WIDE_SLIDE_WIDTH, Inches(0.12), BRAND_PRIMARY)
    title_shape = slide.shapes.title
    place(title_shape, SLIDE_MARGIN, Inches(0.4), CONTENT_WIDTH, Inches(0.95))
    title_shape.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    fill_text(title_shape, title, 30, BRAND_PRIMARY, bold=True)
    add_rectangle(slide, SLIDE_MARGIN, Inches(1.45), Inches(1.2), Inches(0.06), BRAND_ACCENT)
    body = slide.placeholders[1]
    place(body, SLIDE_MARGIN, Inches(1.8), CONTENT_WIDTH, Inches(4.8))
    frame = body.text_frame
    frame.text = bullets[0]
    for bullet in bullets[1:]:
        frame.add_paragraph().text = bullet
    for paragraph in frame.paragraphs:
        paragraph.space_after = Pt(12)
        for run in paragraph.runs:
            style_run(run, 22, TEXT_COLOUR)
    add_rectangle(slide, SLIDE_MARGIN, Inches(6.8), CONTENT_WIDTH, Inches(0.01), RULE_COLOUR)
    add_footer(slide, classification, len(prs.slides))
    slide.notes_slide.notes_text_frame.text = notes


def build_monthly_operations_report(classification):
    doc = new_docx("DOC-001", "Monthly Operations Report", classification, [
        ("Reference", ph("document_reference")),
        ("Reporting period", f"{ph('period_start')} to {ph('period_end')}"),
        ("Prepared by", ph("prepared_by")),
        ("Prepared on", ph("prepared_date")),
        ("Version", ph("version")),
    ])
    doc.add_heading("1. Summary", level=1)
    doc.add_paragraph(ph("summary"))
    doc.add_heading("2. Key metrics", level=1)
    add_table(doc, ["Metric", "Actual", "Target"], [
        [ph(f"metric_{n}_name"), ph(f"metric_{n}_actual"), ph(f"metric_{n}_target")] for n in (1, 2, 3)
    ])
    doc.add_heading("3. Incidents", level=1)
    doc.add_paragraph(f"Incidents recorded this period: {ph('incident_count')}.")
    doc.add_paragraph(ph("incident_summary"))
    doc.add_heading("4. Capacity", level=1)
    doc.add_paragraph(f"Average capacity utilisation: {ph('capacity_utilisation_pct')}.")
    doc.add_paragraph(ph("figure_1_image"))
    doc.add_paragraph(f"Figure 1: {ph('figure_1_caption')}")
    doc.add_heading("5. Actions", level=1)
    add_table(doc, ["Action", "Owner", "Due"], [
        [ph(f"action_{n}_description"), ph(f"action_{n}_owner"), ph(f"action_{n}_due")] for n in (1, 2)
    ])
    doc.add_heading("Appendix A: Data sources", level=1)
    doc.add_paragraph(ph("data_sources"))
    return doc


def build_project_status_report(classification):
    doc = new_docx("DOC-002", "Project Status Report", classification, [
        ("Reference", ph("document_reference")),
        ("Project name", ph("project_name")),
        ("Reporting period", f"{ph('period_start')} to {ph('period_end')}"),
        ("Overall RAG status", ph("overall_rag")),
        ("Prepared by", ph("prepared_by")),
        ("Prepared on", ph("prepared_date")),
        ("Version", ph("version")),
    ])
    doc.add_heading("1. Overview", level=1)
    doc.add_paragraph(ph("summary"))
    doc.add_heading("2. RAG status", level=1)
    add_table(doc, ["Area", "Status", "Comment"], [
        [area.capitalize(), ph(f"rag_{area}"), ph(f"rag_{area}_comment")] for area in AREAS
    ])
    doc.add_heading("3. Milestones", level=1)
    add_table(doc, ["Milestone", "Due", "Status"], [
        [ph(f"milestone_{n}_name"), ph(f"milestone_{n}_due"), ph(f"milestone_{n}_status")] for n in (1, 2, 3)
    ])
    doc.add_heading("4. Budget", level=1)
    doc.add_paragraph(
        f"Approved budget: {ph('budget_approved')}. Spend to date: {ph('budget_spent')}. "
        f"Forecast at completion: {ph('budget_forecast')}."
    )
    doc.add_heading("5. Risks and issues", level=1)
    doc.add_paragraph(f"Top risk: {ph('top_risk')}")
    doc.add_paragraph(f"Top issue: {ph('top_issue')}")
    doc.add_heading("6. Decisions required", level=1)
    doc.add_paragraph(ph("decision_required"))
    return doc


def build_executive_briefing(classification):
    prs = new_pptx("DOC-003", "Executive Briefing")
    add_title_slide(
        prs, classification, ph("document_title"),
        f"{ph('document_reference')}  |  {ph('prepared_date')}  |  {ph('prepared_by')}",
        ph("speaker_notes_1"),
    )
    slides = [
        ("Purpose", [ph("purpose"), f"Decision needed: {ph('decision_needed')}"]),
        ("Situation", [ph("situation_1"), ph("situation_2"), ph("situation_3")]),
        ("Key messages", [ph("key_message_1"), ph("key_message_2"), ph("key_message_3")]),
        ("Financial summary", [
            f"Revenue: {ph('revenue_actual')} against plan of {ph('revenue_plan')}",
            f"Operating margin: {ph('operating_margin_pct')}",
            ph("financial_note"),
        ]),
        ("Risks", [ph("risk_1"), ph("risk_2")]),
        ("Recommendation", [ph("recommendation")]),
        ("Next steps", [ph("next_step_1"), ph("next_step_2"), ph("next_step_3")]),
    ]
    for number, (title, bullets) in enumerate(slides, start=2):
        add_bullet_slide(prs, classification, title, bullets, ph(f"speaker_notes_{number}"))
    return prs


def build_quarterly_business_review(classification):
    prs = new_pptx("DOC-004", "Quarterly Business Review")
    add_title_slide(
        prs, classification, ph("document_title"),
        f"Quarter {ph('quarter_label')}  |  {ph('document_reference')}  |  {ph('prepared_date')}",
        ph("speaker_notes_1"),
    )
    slides = [
        ("Agenda", [
            "Quarter performance", "Customer metrics", "Operational metrics",
            "Financial results", "Priorities for next quarter", "Decisions requested",
        ]),
        ("Quarter performance", [ph("performance_summary"), ph("headline_metric_1"), ph("headline_metric_2")]),
        ("Customer metrics", [
            f"Active customers: {ph('customer_count')}",
            f"Retention: {ph('customer_retention_pct')}",
            f"Net promoter score: {ph('nps_score')}",
        ]),
        ("Operational metrics", [
            f"On-time delivery: {ph('on_time_delivery_pct')}",
            f"Incidents: {ph('incident_count')}",
            ph("capacity_note"),
        ]),
        ("Financial results", [
            f"Revenue: {ph('revenue_actual')} against plan of {ph('revenue_plan')}",
            f"Gross margin: {ph('gross_margin_pct')}",
            ph("financial_commentary"),
        ]),
        ("Priorities for next quarter", [ph("priority_1"), ph("priority_2"), ph("priority_3")]),
        ("Decisions requested", [ph("decision_1"), ph("decision_2")]),
    ]
    for number, (title, bullets) in enumerate(slides, start=2):
        add_bullet_slide(prs, classification, title, bullets, ph(f"speaker_notes_{number}"))
    return prs


def build_annual_performance_review(classification):
    doc = new_docx("DOC-005", "Annual Performance Review", classification, [
        ("Reference", ph("document_reference")),
        ("Review period", f"{ph('period_start')} to {ph('period_end')}"),
        ("Employee name", ph("employee_name")),
        ("Job title", ph("job_title")),
        ("Department", ph("department")),
        ("Line manager", ph("line_manager_name")),
        ("Prepared on", ph("prepared_date")),
        ("Version", ph("version")),
    ])
    doc.add_heading("1. Objectives achieved", level=1)
    add_table(doc, ["Objective", "Weighting", "Rating"], [
        [ph(f"objective_{n}_name"), ph(f"objective_{n}_weighting"), ph(f"objective_{n}_rating")] for n in (1, 2, 3)
    ])
    doc.add_heading("2. Competency ratings", level=1)
    add_table(doc, ["Competency", "Rating", "Evidence"], [
        [ph(f"competency_{n}_name"), ph(f"competency_{n}_rating"), ph(f"competency_{n}_evidence")] for n in (1, 2, 3)
    ])
    doc.add_heading("3. Strengths", level=1)
    doc.add_paragraph(ph("strengths"))
    doc.add_heading("4. Development areas", level=1)
    doc.add_paragraph(ph("development_areas"))
    doc.add_heading("5. Overall rating", level=1)
    doc.add_paragraph(ph("overall_rating"))
    doc.add_heading("6. Employee comments", level=1)
    doc.add_paragraph(ph("employee_comments"))
    doc.add_heading("7. Sign-off", level=1)
    add_table(doc, ["Role", "Name", "Date"], [
        ["Employee", ph("signoff_employee_name"), ph("signoff_employee_date")],
        ["Line manager", ph("signoff_manager_name"), ph("signoff_manager_date")],
        ["HR business partner", ph("signoff_hr_name"), ph("signoff_hr_date")],
    ])
    return doc


def build_vendor_contract_review(classification):
    doc = new_docx("DOC-006", "Vendor Contract Review", classification, [
        ("Reference", ph("document_reference")),
        ("Vendor", ph("vendor_name")),
        ("Contract reference", ph("contract_reference")),
        ("Contract value", ph("contract_value")),
        ("Renewal date", ph("renewal_date")),
        ("Prepared by", ph("prepared_by")),
        ("Prepared on", ph("prepared_date")),
        ("Version", ph("version")),
    ])
    doc.add_heading("1. Contract summary", level=1)
    doc.add_paragraph(ph("contract_summary"))
    doc.add_heading("2. Commercial terms", level=1)
    add_table(doc, ["Term", "Current", "Proposed"], [
        ["Annual value", ph("annual_value_current"), ph("annual_value_proposed")],
        ["Payment terms", ph("payment_terms_current"), ph("payment_terms_proposed")],
        ["Notice period", ph("notice_period_current"), ph("notice_period_proposed")],
    ])
    doc.add_heading("3. Service levels", level=1)
    add_table(doc, ["Service", "Target", "Actual"], [
        [ph(f"sla_{n}_name"), ph(f"sla_{n}_target"), ph(f"sla_{n}_actual")] for n in (1, 2)
    ])
    doc.add_heading("4. Risk assessment", level=1)
    doc.add_paragraph(f"Overall risk rating: {ph('overall_risk_rating')}")
    doc.add_paragraph(ph("risk_1"))
    doc.add_paragraph(ph("risk_2"))
    doc.add_heading("5. Compliance", level=1)
    doc.add_paragraph(f"Data protection review: {ph('data_protection_status')}")
    doc.add_paragraph(f"Information security review: {ph('security_status')}")
    doc.add_heading("6. Recommendation", level=1)
    doc.add_paragraph(ph("recommendation"))
    doc.add_heading("7. Approvals", level=1)
    add_table(doc, ["Role", "Name", "Date"], [
        ["Head of Procurement", ph("approval_procurement_name"), ph("approval_procurement_date")],
        ["General Counsel", ph("approval_legal_name"), ph("approval_legal_date")],
    ])
    return doc


SPECS = [
    {
        "doc_id": "DOC-001", "name": "Monthly Operations Report", "kind": "Report",
        "path": "templates/reports/monthly_operations_report.docx",
        "filename": "OPS-REPORT_YYYY-MM.docx", "max_mb": 5,
        "audience": "Operations leadership", "owner": "Operations Manager",
        "recipients": "COO; Department heads", "frequency": "Monthly",
        "due": "5th working day after month end", "classification": "Internal",
        "pii": "N",
        "handling": "Internal distribution only. Do not forward outside Example Co.",
        "retention": "3 years", "build": build_monthly_operations_report,
    },
    {
        "doc_id": "DOC-002", "name": "Project Status Report", "kind": "Report",
        "path": "templates/reports/project_status_report.docx",
        "filename": "PROJ-STATUS_<project-code>_YYYY-MM-DD.docx", "max_mb": 5,
        "audience": "Project steering group", "owner": "Project Manager",
        "recipients": "Project sponsor; PMO", "frequency": "Fortnightly",
        "due": "Every second Friday by 12:00", "classification": "Internal",
        "pii": "N",
        "handling": "Steering group and PMO only.",
        "retention": "6 years after project close", "build": build_project_status_report,
    },
    {
        "doc_id": "DOC-003", "name": "Executive Briefing", "kind": "Presentation",
        "path": "templates/presentations/executive_briefing.pptx",
        "filename": "EXEC-BRIEF_YYYY-MM-DD.pptx", "max_mb": 20,
        "audience": "Executive team", "owner": "Strategy Lead",
        "recipients": "CEO; CFO", "frequency": "On request",
        "due": "2 working days before the meeting", "classification": "Confidential",
        "pii": "N",
        "handling": "Named recipients only. No forwarding.",
        "retention": "5 years", "build": build_executive_briefing,
    },
    {
        "doc_id": "DOC-004", "name": "Quarterly Business Review", "kind": "Presentation",
        "path": "templates/presentations/quarterly_business_review.pptx",
        "filename": "QBR_YYYY-QN.pptx", "max_mb": 20,
        "audience": "Leadership team", "owner": "Finance Business Partner",
        "recipients": "Leadership team; Board secretary", "frequency": "Quarterly",
        "due": "10 working days after quarter end", "classification": "Confidential",
        "pii": "N",
        "handling": "Named recipients only. Board pack copies logged by the Board secretary.",
        "retention": "7 years", "build": build_quarterly_business_review,
    },
    {
        "doc_id": "DOC-005", "name": "Annual Performance Review", "kind": "Review",
        "path": "templates/reviews/annual_performance_review.docx",
        "filename": "APR_<employee-id>_YYYY.docx", "max_mb": 5,
        "audience": "Employee and line manager", "owner": "Line manager",
        "recipients": "Employee; HR business partner", "frequency": "Annually",
        "due": "Within 10 working days of period end", "classification": "Restricted",
        "pii": "Y",
        "handling": "HR and named recipients only. Store in the HR system. Do not email outside named recipients.",
        "retention": "7 years after employment ends", "build": build_annual_performance_review,
    },
    {
        "doc_id": "DOC-006", "name": "Vendor Contract Review", "kind": "Review",
        "path": "templates/reviews/vendor_contract_review.docx",
        "filename": "VCR_<vendor-code>_YYYY-MM-DD.docx", "max_mb": 5,
        "audience": "Procurement and Legal", "owner": "Procurement Analyst",
        "recipients": "Head of Procurement; General Counsel", "frequency": "Per contract",
        "due": "90 days before renewal date", "classification": "Confidential",
        "pii": "N",
        "handling": "Procurement and Legal only. Do not share with the vendor.",
        "retention": "7 years after contract end", "build": build_vendor_contract_review,
    },
]


UNITS = [
    ("Payments", "PAY"), ("Identity", "IDN"), ("Telemetry", "TEL"), ("Ledger", "LED"),
    ("Edge", "EDG"), ("Batch", "BAT"), ("Storage", "STO"), ("Search", "SRC"),
    ("Notifications", "NOT"), ("Billing", "BIL"), ("Build", "BLD"), ("Data", "DAT"),
    ("Mobile", "MOB"), ("Security", "SEC"), ("Infrastructure", "INF"), ("Customer", "CUS"),
    ("Finance", "FIN"), ("Procurement", "PRO"), ("People", "PEO"), ("Legal", "LGL"),
    ("Operations", "OPS"), ("Sales", "SAL"), ("Support", "SUP"), ("Research", "RES"),
    ("Marketing", "MKT"),
]
# 100 TIDP rows. Each row is one of the six base documents for one business unit, so
# with 25 units and 6 types no two rows share both, and a sample of rows never repeats.
VARIANTS = []
for number in range(1, 101):
    base = SPECS[(number - 1) % len(SPECS)]
    unit, _code = UNITS[(number - 1) % len(UNITS)]
    VARIANTS.append(dict(
        base, doc_id=f"DOC-{number:03d}", base_id=base["doc_id"],
        name=f"{base['name']} ({unit})", unit=unit,
        audience=f"{unit} {base['audience'].lower()}", owner=f"{unit} {base['owner']}",
    ))


def placeholders_in(path):
    """Return the placeholder names found anywhere inside an Office file."""
    names = set()
    with zipfile.ZipFile(path) as archive:
        for part in archive.namelist():
            if part.endswith(".xml"):
                names.update(PLACEHOLDER.findall(archive.read(part).decode("utf-8")))
    return names


def section_titles(path, document):
    if path.suffix == ".docx":
        return [p.text for p in document.paragraphs if p.style.name == "Heading 1"]
    # Skip the title slide: it is a cover, not a required content slide.
    return [slide.shapes.title.text for slide in list(document.slides)[1:]]


def applicable_tests(spec, suffix):
    tests = ALL_TESTS.copy()
    if suffix == ".docx":
        tests.remove("T16")
    return ", ".join(tests)


def tidp_row(spec, sections):
    suffix = Path(spec["path"]).suffix
    return [
        spec["doc_id"], spec["name"], spec["unit"], spec["kind"], spec["path"], suffix[1:],
        spec["filename"], spec["max_mb"], spec["audience"], spec["owner"],
        spec["recipients"], spec["frequency"], spec["due"], spec["classification"],
        spec["pii"], spec["handling"], spec["retention"],
        "; ".join(sections), applicable_tests(spec, suffix), TEMPLATE_VERSION,
        "Template ready",
    ]


def style_header_and_widths(sheet):
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=BRAND_PRIMARY)
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for column in sheet.columns:
        sheet.column_dimensions[column[0].column_letter].width = 26
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions


def write_tidp(rows, used_in):
    workbook = Workbook()
    tidp = workbook.active
    tidp.title = "TIDP"
    tidp.append(TIDP_COLUMNS)
    for row in rows:
        tidp.append(row)
    style_header_and_widths(tidp)

    dictionary = workbook.create_sheet("Field Dictionary")
    dictionary.append(["Field", "Type", "Required", "Used in"])
    for name in sorted(used_in):
        dictionary.append([name, field_type(name), "Y", ", ".join(sorted(set(used_in[name])))])
    style_header_and_widths(dictionary)

    about = workbook.create_sheet("About")
    for row in ABOUT_ROWS:
        about.append(row)
    style_header_and_widths(about)
    about.column_dimensions["A"].width = 30
    about.column_dimensions["B"].width = 100

    output = ROOT / "tidp" / "task_information_delivery_plan.xlsx"
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)


def main():
    used_in = {}
    sections = {}
    for spec in SPECS:
        path = ROOT / spec["path"]
        path.parent.mkdir(parents=True, exist_ok=True)
        document = spec["build"](spec["classification"].upper())
        document.save(path)
        for name in placeholders_in(path):
            used_in.setdefault(name, []).append(path.name)
        sections[spec["doc_id"]] = section_titles(path, document)
        print(f"Wrote {spec['path']}")
    tidp_rows = [tidp_row(variant, sections[variant["base_id"]]) for variant in VARIANTS]
    write_tidp(tidp_rows, used_in)
    print(f"Wrote tidp/task_information_delivery_plan.xlsx ({len(tidp_rows)} rows)")


if __name__ == "__main__":
    main()
