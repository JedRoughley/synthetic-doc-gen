"""The 25 document tests (T01-T25). Each check reads a generated file and returns (passed, detail).

Checks read the file as it is saved in the output folder. The matrix therefore
records what the file actually contains, not what was injected into it.
"""
import re
import zipfile
from datetime import date
from functools import lru_cache

from spellchecker import SpellChecker

from content import vocabulary
from model import all_text, read_model
from reference import (EMAIL, FOREIGN_CURRENCY, GLOSSARY, NI_NUMBER, PHONE, SAMPLE_NAMES,
                       flesch, is_reserved_email)

TEMPLATE_AUTHOR = "Example Co. Document Templates"
FILLER_PHRASES = ["lorem ipsum", "insert here", "click here", "enter text", "sample text",
                  "your text", "replace this", "describe"]
PLACEHOLDER_TOKENS = re.compile(r"\{\{|\}\}|<<|>>|\[TBD|\bTBD\b|\bXXX\b|\[insert", re.I)
MONTHS = ("January|February|March|April|May|June|July|August|September|October|November|December")
NON_ISO_DATE = re.compile(rf"\b\d{{1,2}}/\d{{1,2}}/\d{{2,4}}\b|\b\d{{1,2}} (?:{MONTHS}) \d{{4}}\b")
ISO_DATE = re.compile(r"\b\d{4}-\d{2}-\d{2}\b")
NUMBER = re.compile(r"-?\d[\d,]*(?:\.\d+)?")


def passed(detail="ok"):
    return True, detail


def failed(detail):
    return False, detail


def body_paragraphs(model):
    for section in model["sections"]:
        for block in section["blocks"]:
            if block["kind"] == "p":
                yield block["text"]


def headings_numbered(model):
    return {int(m.group(1)): title for title in model["titles"] if (m := re.match(r"(\d+)\.", title))}


def pattern_regex(pattern):
    """Turn a TIDP filename pattern such as OPS-REPORT_YYYY-MM.docx into a regex."""
    parts = []
    for token in re.split(r"(<[^>]+>|YYYY|MM|DD|QN)", pattern):
        if token.startswith("<"):
            parts.append("[A-Za-z0-9-]+")
        elif token == "YYYY":
            parts.append(r"\d{4}")
        elif token in ("MM", "DD"):
            parts.append(r"\d{2}")
        elif token == "QN":
            parts.append("Q[1-4]")
        else:
            parts.append(re.escape(token))
    return re.compile("".join(parts))


@lru_cache(maxsize=1)
def spell_checker():
    return SpellChecker(language="en")


@lru_cache(maxsize=None)
def template_words(template_path):
    """Words in the template wording itself. These are project text, so they are allowed."""
    return set(re.findall(r"[a-z]+", all_text(read_model(template_path)).lower()))


# --- Conformance -----------------------------------------------------------

def t01(ctx):
    found = ctx["model"]["core"]["identifier"]
    return passed(found) if found == ctx["spec"]["Doc ID"] else failed(f"identifier is {found!r}")


def t02(ctx):
    found = ctx["model"]["core"]["version"]
    want = ctx["spec"]["Template version"]
    return passed(found) if found == want else failed(f"version is {found!r}, TIDP says {want!r}")


def t03(ctx):
    required = ctx["spec"]["Required sections / slides"].split("; ")
    titles = ctx["model"]["titles"]
    position = -1
    for item in required:
        if item not in titles[position + 1:]:
            return failed(f"missing or out of order: {item!r}")
        position = titles.index(item, position + 1)
    return passed(f"{len(required)} required items in order")


def t04(ctx):
    required = set(ctx["spec"]["Required sections / slides"].split("; "))
    extra = [t for t in ctx["model"]["titles"] if t not in required]
    return passed() if not extra else failed(f"unexpected: {extra}")


def t05(ctx):
    found = ctx["filename"]
    if pattern_regex(ctx["spec"]["Output filename pattern"]).fullmatch(found):
        return passed(found)
    return failed(f"{found!r} does not match {ctx['spec']['Output filename pattern']!r}")


# --- Completeness ----------------------------------------------------------

def t06(ctx):
    hits = PLACEHOLDER_TOKENS.findall(all_text(ctx["model"]))
    return passed() if not hits else failed(f"placeholder tokens left: {sorted(set(hits))[:5]}")


def t07(ctx):
    text = all_text(ctx["model"]).lower()
    hits = [p for p in FILLER_PHRASES if p in text]
    return passed() if not hits else failed(f"filler text: {hits}")


def t08(ctx):
    empty = [k for k, v in ctx["record"]["values"].items() if not k.endswith("_image") and not str(v).strip()]
    author = ctx["model"]["core"]["author"]
    if empty:
        return failed(f"empty record fields: {empty[:5]}")
    return passed() if author and author.strip() else failed("core author is empty")


def t09(ctx):
    empty = []
    for section in ctx["model"]["content"]:
        has_content = any(
            (b["kind"] == "p" and b["text"].strip()) or b["kind"] in ("table", "pic")
            for b in section["blocks"]
        )
        if not has_content:
            empty.append(section["heading"])
    return passed() if not empty else failed(f"empty sections: {empty}")


def t10(ctx):
    problems = []
    for section in ctx["model"]["sections"]:
        for block in section["blocks"]:
            if block["kind"] != "table":
                continue
            rows = block["rows"]
            if not all(cell.strip() for cell in rows[0]):
                problems.append("blank header cell")
            if any(not cell.strip() for row in rows[1:] for cell in row):
                problems.append("blank data cell")
    return passed() if not problems else failed(", ".join(sorted(set(problems))))


def t11(ctx):
    missing = []
    count = 0
    for section in ctx["model"]["sections"]:
        blocks = section["blocks"]
        for i, block in enumerate(blocks):
            if block["kind"] != "pic":
                continue
            count += 1
            caption = blocks[i + 1]["text"] if i + 1 < len(blocks) and blocks[i + 1]["kind"] == "p" else ""
            if not block["descr"].strip():
                missing.append("alt text")
            if not caption.startswith("Figure"):
                missing.append("caption")
    if count == 0:
        return passed("no figures, so not applicable")
    return passed(f"{count} figures") if not missing else failed(f"missing {sorted(set(missing))}")


# --- Language --------------------------------------------------------------

def t12(ctx):
    text = EMAIL.sub(" ", all_text(ctx["model"]))
    words = {w.lower() for w in re.findall(r"\b[A-Za-z][a-z]{2,}\b", text)}
    allowed = vocabulary() | template_words(ctx["template"]) | set(
        w.lower() for name in SAMPLE_NAMES for w in name.split())
    unknown = sorted(spell_checker().unknown(words) - allowed)
    return passed() if not unknown else failed(f"unknown words: {unknown[:8]}")


def t13(ctx):
    hits = []
    for line in all_text(ctx["model"]).split("\n"):
        hits += re.findall(r"\b(\w+)\s+\1\b", line, re.I)
    return passed() if not hits else failed(f"doubled words: {hits[:5]}")


def t14(ctx):
    text = all_text(ctx["model"]).lower()
    hits = []
    for preferred, synonyms in GLOSSARY.items():
        for synonym in synonyms:
            if re.search(rf"\b{re.escape(synonym)}s?\b", text):
                hits.append(f"{synonym!r} for {preferred!r}")
    return passed() if not hits else failed("; ".join(hits))


def t15(ctx):
    worst = []
    for paragraph in body_paragraphs(ctx["model"]):
        words = paragraph.split()
        if len(words) < 5:
            continue
        sentences = [s for s in re.split(r"[.!?]+", paragraph) if s.strip()]
        average = len(words) / max(1, len(sentences))
        if average > 25:
            worst.append(f"{average:.0f} words per sentence")
        if len(words) >= 40 and flesch(paragraph) < 40:
            worst.append(f"Flesch {flesch(paragraph):.0f}")
    return passed() if not worst else failed("; ".join(worst[:3]))


def t16(ctx):
    model = ctx["model"]
    if model["kind"] != "pptx":
        return passed("not applicable to Word")
    problems = []
    for index, title in enumerate(model["titles"], start=2):
        if len(title.split()) > 10:
            problems.append(f"slide {index} title too long")
    for index, count in enumerate(model["slide_bullets"], start=2):
        if count > 6:
            problems.append(f"slide {index} has {count} bullets")
    for index, note in enumerate(model["notes"], start=1):
        if not note.strip():
            problems.append(f"slide {index} has no notes")
    return passed() if not problems else failed("; ".join(problems[:4]))


# --- Data ------------------------------------------------------------------

def t17(ctx):
    text = all_text(ctx["model"])
    bad = []
    for found in ISO_DATE.findall(text):
        try:
            date.fromisoformat(found)
        except ValueError:
            bad.append(found)
    bad += NON_ISO_DATE.findall(text)
    values = ctx["record"]["values"]
    start = date.fromisoformat(values["period_start"]) if "period_start" in values else None
    end = date.fromisoformat(values["period_end"]) if "period_end" in values else None
    if start and end and not start <= end:
        bad.append("period start after period end")
    if end and end > ctx["as_of"]:
        bad.append("period ends in the future")
    return passed() if not bad else failed(f"bad dates: {bad[:4]}")


def parse_number(cell):
    text = cell.replace("£", "").replace(",", "").replace("%", "").strip()
    try:
        return float(text)
    except ValueError:
        return None


def t18(ctx):
    problems, checked = [], 0
    for section in ctx["model"]["sections"]:
        for block in section["blocks"]:
            if block["kind"] != "table":
                continue
            header, rows = block["rows"][0], block["rows"][1:]
            data = [r for r in rows if not r[0].startswith("Total")]
            totals = [r for r in rows if r[0].startswith("Total")]
            for c, title in enumerate(header):
                if c == 0:
                    continue
                values = [parse_number(r[c]) for r in data]
                if any(v is None for v in values):
                    continue
                if "Share" in title or "Weighting" in title:
                    checked += 1
                    if abs(sum(values) - 100) > 0.5:
                        problems.append(f"{title} sums to {sum(values):.1f}")
                for total_row in totals:
                    total = parse_number(total_row[c])
                    if total is None:
                        continue
                    checked += 1
                    tolerance = 0.5 if "%" in total_row[c] else 0.01
                    if abs(sum(values) - total) > tolerance:
                        problems.append(f"total {total} vs sum {sum(values):.2f} in {title!r}")
    if problems:
        return failed("; ".join(problems[:3]))
    return passed(f"{checked} totals checked")


def t19(ctx):
    text = all_text(ctx["model"])
    if FOREIGN_CURRENCY.search(text):
        return failed(f"foreign currency: {FOREIGN_CURRENCY.search(text).group(0)}")
    bad = [m for m in re.findall(r"£[\d,]+(?:\.\d+)?", text)
           if not re.fullmatch(r"£\d{1,3}(?:,\d{3})*(?:\.\d{2})?", m)]
    return passed() if not bad else failed(f"bad currency format: {bad[:3]}")


def t20(ctx):
    model = ctx["model"]
    numbered = headings_numbered(model)
    text = all_text(model)
    problems = []
    for found in re.findall(r"Section (\d+)", text):
        if int(found) not in numbered:
            problems.append(f"Section {found}")
    for found in re.findall(r"slide (\d+)", text):
        if not 1 <= int(found) <= model["slide_count"]:
            problems.append(f"slide {found}")
    for kind in ("Figure", "Table"):
        for found in set(re.findall(rf"{kind} (\d+)", text)):
            if not re.search(rf"^{kind} {found}:", text, re.M):
                problems.append(f"{kind} {found}")
    for letter in set(re.findall(r"Appendix ([A-Z])\b", text)):
        if not any(t.startswith(f"Appendix {letter}:") for t in model["titles"]):
            problems.append(f"Appendix {letter}")
    return passed() if not problems else failed(f"unresolved: {problems[:4]}")


# --- Security --------------------------------------------------------------

def t21(ctx):
    expected = ctx["spec"]["Classification"].upper()
    marking = re.compile(rf"\b{expected}\b")
    model = ctx["model"]
    if model["kind"] == "docx":
        return passed(expected) if marking.search(" ".join(model["headers"])) else failed(f"header lacks {expected}")
    bad = [f for f in model["footers"] if not marking.search(f)]
    if len(model["footers"]) != model["slide_count"] or bad:
        return failed(f"{len(model['footers'])} footers for {model['slide_count']} slides, {len(bad)} wrong")
    return passed(f"{expected} on every slide")


def t22(ctx):
    text = all_text(ctx["model"])
    pii_allowed = ctx["spec"]["Contains PII"] == "Y"
    problems = []
    for match in EMAIL.finditer(text):
        if not pii_allowed or not is_reserved_email(match.group(0)):
            problems.append(f"email {match.group(0)}")
    if PHONE.search(text):
        problems.append("phone number")
    if NI_NUMBER.search(text):
        problems.append("National Insurance number")
    if not pii_allowed:
        problems += [f"name {name}" for name in SAMPLE_NAMES if name in text]
    return passed() if not problems else failed("; ".join(problems[:4]))


def t23(ctx):
    expected = f"Classification: {ctx['spec']['Classification'].upper()}"
    found = ctx["model"]["core"]["keywords"] or ""
    if found.strip() == expected:
        return passed(expected)
    return failed(f"keywords are {found!r}, TIDP says {expected!r}")


def t24(ctx):
    problems = []
    with zipfile.ZipFile(ctx["plain"]) as archive:
        names = archive.namelist()
        if any("comments" in n for n in names):
            problems.append("comments part")
        for name in names:
            if name.endswith(".xml"):
                xml = archive.read(name).decode("utf-8", "ignore")
                if re.search(r"<w:(ins|del|vanish)\b", xml):
                    problems.append("tracked change or hidden text")
                if 'show="0"' in xml:
                    problems.append("hidden slide")
    if ctx["model"]["core"]["author"] == TEMPLATE_AUTHOR:
        problems.append("template author left in properties")
    return passed() if not problems else failed("; ".join(sorted(set(problems))))


def t25(ctx):
    core = ctx["model"]["core"]
    if not (core["title"] and core["subject"]):
        return failed("title or subject not set")
    size_mb = ctx["output"].stat().st_size / (1024 * 1024)
    limit = float(ctx["spec"]["Max file size (MB)"])
    if size_mb > limit:
        return failed(f"{size_mb:.2f} MB exceeds {limit} MB")
    return passed(f"{size_mb:.2f} MB")


CHECKS = {f"T{n:02d}": fn for n, fn in enumerate(
    [t01, t02, t03, t04, t05, t06, t07, t08, t09, t10, t11, t12, t13, t14, t15,
     t16, t17, t18, t19, t20, t21, t22, t23, t24, t25], start=1)}


def run_checks(ctx, test_ids):
    results = {}
    for test_id in test_ids:
        ok, detail = CHECKS[test_id](ctx)
        results[test_id] = {"passed": ok, "detail": detail}
    return results
