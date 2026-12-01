"""Read a generated Word or PowerPoint file into one structure.

Every check works on this structure, so each test is written once and applies
to both formats in the same way.
"""
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

COMPANY = "Example Co."


def read_model(path):
    if path.suffix == ".docx":
        return read_docx(path)
    return read_pptx(path)


def read_docx(path):
    doc = Document(path)
    sections = [{"heading": None, "blocks": []}]
    for element in doc.element.body.iterchildren():
        if element.tag == qn("w:p"):
            paragraph = Paragraph(element, doc)
            if paragraph.style.name == "Heading 1":
                sections.append({"heading": paragraph.text, "blocks": []})
            elif element.xpath(".//wp:docPr"):
                descr = element.xpath(".//wp:docPr")[0].get("descr", "")
                sections[-1]["blocks"].append({"kind": "pic", "descr": descr})
            else:
                sections[-1]["blocks"].append({"kind": "p", "text": paragraph.text})
        elif element.tag == qn("w:tbl"):
            table = Table(element, doc)
            rows = [[cell.text for cell in row.cells] for row in table.rows]
            sections[-1]["blocks"].append({"kind": "table", "rows": rows})
    section = doc.sections[0]
    core = doc.core_properties
    return {
        "kind": "docx",
        "core": {"title": core.title, "subject": core.subject, "author": core.author,
                 "identifier": core.identifier, "version": core.version, "keywords": core.keywords},
        "headers": [p.text for p in section.header.paragraphs],
        "footers": [p.text for p in section.footer.paragraphs],
        "sections": sections,
        "content": [s for s in sections if s["heading"] is not None],
        "titles": [s["heading"] for s in sections if s["heading"] is not None],
        "notes": [],
        "slide_bullets": [],
        "slide_count": 0,
    }


def read_pptx(path):
    prs = Presentation(path)
    sections, footers, notes, bullets = [], [], [], []
    for slide in prs.slides:
        title_shape = slide.shapes.title
        title = title_shape.text if title_shape is not None else ""
        blocks = []
        bullet_count = 0
        for shape in slide.shapes:
            if title_shape is not None and shape.shape_id == title_shape.shape_id:
                continue
            if shape.has_table:
                rows = [[cell.text for cell in row.cells] for row in shape.table.rows]
                blocks.append({"kind": "table", "rows": rows})
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                blocks.append({"kind": "pic", "descr": shape._element.nvPicPr.cNvPr.get("descr", "")})
            elif shape.has_text_frame:
                text = shape.text_frame.text
                if text.startswith(COMPANY) and "|" in text and shape.top > Inches(6.5):
                    footers.append(text)
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    blocks.append({"kind": "p", "text": paragraph.text})
                if shape.is_placeholder and shape.placeholder_format.idx == 1:
                    bullet_count = len([p for p in shape.text_frame.paragraphs if p.text.strip()])
        sections.append({"heading": title, "blocks": blocks})
        notes.append(slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else "")
        bullets.append(bullet_count)
    core = prs.core_properties
    return {
        "kind": "pptx",
        "core": {"title": core.title, "subject": core.subject, "author": core.author,
                 "identifier": core.identifier, "version": core.version, "keywords": core.keywords},
        "headers": [],
        "footers": footers,
        "sections": sections,
        "content": sections[1:],
        "titles": [s["heading"] for s in sections[1:]],
        "notes": notes,
        "slide_bullets": bullets,
        "slide_count": len(sections),
    }


def all_text(model):
    """Every piece of human-readable text in the document, for text-level checks."""
    parts = list(model["headers"]) + list(model["footers"]) + list(model["notes"])
    parts += [value for value in model["core"].values() if value]
    for section in model["sections"]:
        if section["heading"]:
            parts.append(section["heading"])
        for block in section["blocks"]:
            if block["kind"] == "p":
                parts.append(block["text"])
            elif block["kind"] == "table":
                parts.extend(cell for row in block["rows"] for cell in row)
    return "\n".join(parts)
