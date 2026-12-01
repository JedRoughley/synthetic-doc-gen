"""Fault injectors. Each one breaks a document in one specific way, so the matching test should fail.

A fault works on the in-memory Word or PowerPoint object before it is saved.
Every fault returns a description of where it was placed (for example, the
section or slide and the element), or None when it could not be applied to this
document. A None result means the test is expected to pass.

Injected text is a copy of a neighbouring paragraph, so it keeps the font, size
and spacing of the text around it.
"""
import copy
import re

from docx.oxml.ns import qn
from pptx.util import Inches, Pt

from checks import TEMPLATE_AUTHOR, parse_number
from reference import SAMPLE_NAMES, gbp

COMPANY = "Example Co."
LONG_SENTENCES = (
    "The team reviewed every open item across all of the work and confirmed a named owner for each action "
    "before the next planning meeting so that each dependency could be tracked through to completion without "
    "any further delay to the wider schedule. Each owner then agreed the revised dates with the affected teams, "
    "recorded the decisions in the shared log, and confirmed that the remaining risks had been understood, "
    "accepted, and monitored by the steering group during the rest of the period."
)
TEXT_FAULTS = {
    "T06": "[TBD: confirm the figure with the owner]",
    "T07": "Insert here: confirm the figure with the owner.",
    "T12": "We will recieve the final sign-off next week.",
    "T13": "The the service restarted during the change window.",
    "T14": "Two clients raised the issue during the period.",
    "T15": LONG_SENTENCES,
    "T17": "Reported on 03/04/2026 for the period.",
    "T19": "The budget for the period is £4500 before any adjustment.",
    "T22": "Contact j.harper@gmail.com for the full detail.",
}
CORE_FAULTS = {
    "T01": ("identifier", "DOC-099"),
    "T02": ("version", "0.9"),
    "T08": ("author", ""),
    "T23": ("keywords", "Classification: PUBLIC"),
    "T24": ("author", TEMPLATE_AUTHOR),
    "T25": ("title", ""),
}


def localname(element):
    return element.tag.split("}")[-1]


def docx_headings(doc):
    return [p for p in doc.paragraphs if p.style.name == "Heading 1"]


def body_shape(slide):
    return next((s for s in slide.placeholders if s.placeholder_format.idx == 1), None)


def bullet_count(slide):
    body = body_shape(slide)
    if body is None:
        return 0
    return len([p for p in body.text_frame.paragraphs if p.text.strip()])


def slide_title(slide):
    return slide.shapes.title.text if slide.shapes.title is not None else ""


def clone_paragraph(paragraph, text):
    """Copy a paragraph's formatting and first run, and give the copy new text."""
    element = copy.deepcopy(paragraph)
    run = copy.deepcopy(next(child for child in paragraph if localname(child) == "r"))
    for child in list(element):
        if localname(child) in ("r", "fld", "hyperlink"):
            element.remove(child)
    texts = [child for child in run if localname(child) == "t"]
    texts[0].text = text
    for extra in texts[1:]:
        run.remove(extra)
    ends = [child for child in element if localname(child) == "endParaRPr"]
    if ends:
        ends[0].addprevious(run)
    else:
        element.append(run)
    return element


def is_normal_text(element):
    if localname(element) != "p":
        return False
    style = element.xpath("./w:pPr/w:pStyle/@w:val")
    has_text = any(t.text for t in element.iter(qn("w:t")))
    return has_text and (not style or style[0] == "Normal")


def word_reference(elements):
    """The last Normal-style paragraph with text in a list of Word elements."""
    candidates = [e for e in elements if is_normal_text(e)]
    return candidates[-1] if candidates else None


def place_word(doc, element, anchor):
    """Insert a Word element before anchor, or at the end of the body when anchor is None."""
    if anchor is None:
        doc.element.body.sectPr.addprevious(element)
    else:
        anchor.addprevious(element)


def section_elements(doc, index):
    """Elements that make up one Word section, excluding its heading."""
    headings = docx_headings(doc)
    stops = {h._p for h in headings[index + 1:]}
    elements, node = [], headings[index]._p.getnext()
    while node is not None and node not in stops and node.tag != qn("w:sectPr"):
        elements.append(node)
        node = node.getnext()
    return elements


def pick_unused(rng, candidates, used):
    free = [c for c in candidates if c not in used]
    if not free:
        return None
    choice = free[rng.randrange(len(free))]
    used.add(choice)
    return choice


def format_like(old, value):
    """Format a new total in the same style as the old one."""
    if "£" in old:
        return gbp(value)
    if "%" in old:
        return f"{value:.1f}%"
    return f"{value:,.0f}" if float(value).is_integer() else f"{value:,.1f}"


def set_cell_text(cell, text):
    """Change a table cell's text, keeping the formatting of its first run."""
    paragraphs = cell.text_frame.paragraphs if hasattr(cell, "text_frame") else cell.paragraphs
    first = paragraphs[0]
    if first.runs:
        first.runs[0].text = text
        for run in first.runs[1:]:
            run._r.getparent().remove(run._r)
    else:
        first.text = text


def all_tables(kind, doc):
    """(table, where) pairs, where being the location label used in fault descriptions."""
    if kind == "docx":
        return [(t, "Word") for t in doc.tables]
    found = []
    for number, slide in enumerate(doc.slides, start=1):
        for shape in slide.shapes:
            if shape.has_table:
                found.append((shape.table, f"PowerPoint slide {number}"))
    return found


def inject_text(kind, doc, rng, text, used):
    """Add a paragraph that copies the formatting of the text around it."""
    if kind == "docx":
        headings = docx_headings(doc)
        free = [i for i in range(len(headings)) if i not in used]
        if not free:
            return None
        index = free[rng.randrange(len(free))]
        reference = word_reference(section_elements(doc, index)) or word_reference(list(doc.element.body))
        if reference is None:
            return None
        anchor = headings[index + 1]._p if index + 1 < len(headings) else None
        place_word(doc, clone_paragraph(reference, text), anchor)
        return f"Word: section '{headings[index].text}', added as the last paragraph of the section"
    free = [i for i in range(1, len(doc.slides))
            if i not in used and bullet_count(list(doc.slides)[i]) < 6]
    if not free:
        return None
    index = free[rng.randrange(len(free))]
    slide = list(doc.slides)[index]
    body = body_shape(slide)
    reference = next((p._p for p in body.text_frame.paragraphs if p.runs), None) if body else None
    if reference is None:
        return None
    body.text_frame._txBody.append(clone_paragraph(reference, text))
    return f"PowerPoint: slide {index + 1} '{slide_title(slide)}', added as the last bullet"


def apply_fault(test_id, kind, doc, rng, spec, used, state):
    """Apply one fault. Returns a location description, or None if it could not be applied."""
    if test_id == "T22" and spec["Contains PII"] != "Y":
        return inject_text(kind, doc, rng, f"Owner contact: {rng.choice(SAMPLE_NAMES)}.", used)
    if test_id == "T20":
        text = "The results are set out in Section 9." if kind == "docx" else "The results are shown on slide 14."
        return inject_text(kind, doc, rng, text, used)
    if test_id in TEXT_FAULTS:
        return inject_text(kind, doc, rng, TEXT_FAULTS[test_id], used)
    if test_id in CORE_FAULTS:
        name, value = CORE_FAULTS[test_id]
        old = getattr(doc.core_properties, name)
        setattr(doc.core_properties, name, value)
        return f"Core properties: {name} changed from {old!r} to {value!r}"
    if test_id == "T04":
        return add_unexpected(kind, doc, spec)
    if test_id == "T03":
        return remove_section(kind, doc, rng, used)
    if test_id == "T09":
        return empty_section(kind, doc, rng, used)
    if test_id == "T10":
        return blank_cell(kind, doc, rng)
    if test_id == "T11":
        return strip_alt_text(kind, doc, rng)
    if test_id == "T16":
        return overfill_slide(doc, rng)
    if test_id == "T18":
        return break_total(kind, doc, rng)
    if test_id == "T21":
        return break_marking(kind, doc, spec)
    return None


def add_unexpected(kind, doc, spec):
    if kind == "docx":
        doc.add_heading("Appendix B: Working notes", level=1)
        reference = word_reference(list(doc.element.body))
        if reference is not None:
            place_word(doc, clone_paragraph(reference, "Notes kept for the working group."), None)
        return "Word: new heading 'Appendix B: Working notes' added at the end of the document"
    slide = doc.slides.add_slide(doc.slide_layouts[1])
    slide.shapes.title.text = "Working notes"
    body = slide.placeholders[1].text_frame
    body.text = "Notes kept for the working group."
    body.paragraphs[0].runs[0].font.size = Pt(18)
    slide.notes_slide.notes_text_frame.text = "Notes kept for the working group."
    box = slide.shapes.add_textbox(Inches(0.5), Inches(6.9), Inches(9), Inches(0.4))
    box.text_frame.text = f"{COMPANY}  |  {spec['Classification'].upper()}  |  Working copy"
    box.text_frame.paragraphs[0].runs[0].font.size = Pt(10)
    return f"PowerPoint: new slide {len(doc.slides)} 'Working notes' added at the end"


def remove_section(kind, doc, rng, used):
    if kind == "docx":
        referenced = {int(n) for n in re.findall(r"Section (\d+)", "\n".join(p.text for p in doc.paragraphs))}
        headings = docx_headings(doc)
        candidates = [i for i, h in enumerate(headings) if not (re.match(r"(\d+)\.", h.text)
                      and int(re.match(r"(\d+)\.", h.text).group(1)) in referenced)]
        index = pick_unused(rng, candidates, used)
        if index is None:
            return None
        title = headings[index].text
        elements = section_elements(doc, index)
        for element in elements:
            element.getparent().remove(element)
        heading = headings[index]._p
        heading.getparent().remove(heading)
        return f"Word: section '{title}' removed (heading and {len(elements)} blocks)"
    slides = list(doc.slides._sldIdLst)
    index = pick_unused(rng, list(range(1, len(slides))), used)
    if index is None:
        return None
    title = slide_title(list(doc.slides)[index])
    doc.part.drop_rel(slides[index].rId)
    doc.slides._sldIdLst.remove(slides[index])
    return f"PowerPoint: slide {index + 1} '{title}' removed"


def empty_section(kind, doc, rng, used):
    if kind == "docx":
        index = pick_unused(rng, list(range(len(docx_headings(doc)))), used)
        if index is None:
            return None
        title = docx_headings(doc)[index].text
        elements = section_elements(doc, index)
        for element in elements:
            element.getparent().remove(element)
        return f"Word: section '{title}' emptied ({len(elements)} blocks removed, heading kept)"
    index = pick_unused(rng, list(range(1, len(doc.slides))), used)
    if index is None:
        return None
    slide = list(doc.slides)[index]
    for shape in list(slide.shapes):
        if shape.has_text_frame and shape.text_frame.text.startswith(COMPANY) and shape.top > Inches(6.5):
            continue
        if shape.is_placeholder and shape.placeholder_format.idx == 0:
            continue
        shape._element.getparent().remove(shape._element)
    return f"PowerPoint: slide {index + 1} '{slide_title(slide)}' emptied (body, tables and pictures removed)"


def blank_cell(kind, doc, rng):
    options = []
    for table, where in all_tables(kind, doc):
        for r, row in enumerate(table.rows):
            if r > 0 and not row.cells[0].text.startswith("Total"):
                options.append((table, r, where))
    if not options:
        return None
    table, r, where = options[rng.randrange(len(options))]
    header, label = table.rows[0].cells[0].text, table.cell(r, 0).text
    set_cell_text(table.cell(r, 0), "")
    return f"{where}: table with header '{header}', row '{label}', first column cleared"


def strip_alt_text(kind, doc, rng):
    if kind == "docx":
        nodes = doc.element.body.xpath(".//wp:docPr")
        if not nodes:
            return None
        k = rng.randrange(len(nodes))
        old = nodes[k].get("descr", "")
        nodes[k].set("descr", "")
        return f"Word: picture {k + 1} of {len(nodes)}, alt text '{old[:60]}' cleared"
    pictures = [(n, s) for n, slide in enumerate(doc.slides, start=1)
                for s in slide.shapes if s.shape_type == 13]
    if not pictures:
        return None
    number, shape = pictures[rng.randrange(len(pictures))]
    old = shape._element.nvPicPr.cNvPr.get("descr", "")
    shape._element.nvPicPr.cNvPr.set("descr", "")
    return f"PowerPoint slide {number}, picture alt text '{old[:60]}' cleared"


def overfill_slide(doc, rng):
    slides = list(doc.slides)[1:]
    index = rng.randrange(len(slides))
    slide = slides[index]
    body = body_shape(slide)
    reference = next((p._p for p in body.text_frame.paragraphs if p.runs), None) if body else None
    if reference is None:
        return None
    added = 0
    while bullet_count(slide) < 7:
        body.text_frame._txBody.append(clone_paragraph(reference, "Additional point for the discussion."))
        added += 1
    return f"PowerPoint: slide {index + 2} '{slide_title(slide)}' body raised to 7 bullets ({added} added)"


def break_total(kind, doc, rng):
    options = []
    for table, where in all_tables(kind, doc):
        rows = list(table.rows)
        if rows[-1].cells[0].text.startswith("Total"):
            for c in range(1, len(rows[-1].cells)):
                if parse_number(rows[-1].cells[c].text) is not None:
                    options.append((table, len(rows) - 1, c, where))
    if not options:
        return None
    table, r, c, where = options[rng.randrange(len(options))]
    cell = table.cell(r, c)
    old = cell.text
    new = format_like(old, parse_number(old) + 7)
    set_cell_text(cell, new)
    column = table.rows[0].cells[c].text
    return f"{where}: table with header '{table.rows[0].cells[0].text}', total row, column '{column}' changed from {old} to {new}"


def break_marking(kind, doc, spec):
    expected = spec["Classification"].upper()
    marking = re.compile(rf"\b{expected}\b")
    if kind == "docx":
        for paragraph in doc.sections[0].header.paragraphs:
            for run in paragraph.runs:
                if marking.search(run.text):
                    run.text = marking.sub("PUBLIC", run.text)
                    return f"Word: page header, '{expected}' changed to 'PUBLIC'"
        return None
    for slide in list(doc.slides)[1:2]:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.startswith(COMPANY):
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if marking.search(run.text):
                            run.text = marking.sub("PUBLIC", run.text)
                            return f"PowerPoint slide 2, footer, '{expected}' changed to 'PUBLIC'"
    return None
