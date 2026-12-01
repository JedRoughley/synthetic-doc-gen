"""Generate documents, pick tests for each, inject faults, run the checks and write the matrix.

Run from the doc_gen folder:

    python generator/pipeline.py --count 12 --seed 7

For each document the pipeline:
  1. picks a document row from the TIDP (sampled without repeats)
  2. picks a random subset of that type's applicable tests (0 to --max-tests)
  3. builds the document from its template, with text, tables and charts
  4. injects a fault for some selected tests, so those tests should fail
  5. saves the file and runs the checks

The matrix records the checks' actual results. The injected faults are compared
with them, and any disagreement is reported.
"""
import argparse
import csv
import json
import random
import shutil
from datetime import date
from itertools import combinations
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from checks import run_checks
from faults import apply_fault
from model import all_text, read_model
from records import build_record
from render_docx import render_docx
from render_pptx import render_pptx
from tidp import ROOT, load_tidp

TEST_IDS = [f"T{n:02d}" for n in range(1, 26)]
PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
FAIL_FILL = PatternFill("solid", fgColor="FFC7CE")
NOT_SELECTED = "-"


def output_name(pattern, values, as_of):
    """Fill a TIDP filename pattern from the record values."""
    name = pattern
    name = name.replace("<project-code>", values.get("project_name", "PROJECT").split()[-1].upper())
    name = name.replace("<employee-id>", values.get("document_reference", "APR-0000").split("-")[-1])
    name = name.replace("<vendor-code>", values.get("vendor_name", "VENDOR").split()[0].upper())
    name = name.replace("YYYY-MM-DD", values.get("prepared_date", as_of.isoformat()))
    name = name.replace("YYYY-MM", values.get("period_end", as_of.isoformat())[:7])
    name = name.replace("YYYY-QN", values.get("quarter_label", "2026 Q3").replace(" ", "-"))
    name = name.replace("YYYY", values.get("period_start", as_of.isoformat())[:4])
    return name


def build_document(spec, record, workdir):
    """Return the in-memory document and its kind, with the classification set in its properties."""
    template = spec["Template path"]
    if template.suffix == ".docx":
        doc, kind = render_docx(template, record, workdir), "docx"
    else:
        doc, kind = render_pptx(template, record, workdir), "pptx"
    doc.core_properties.identifier = spec["Doc ID"]
    doc.core_properties.keywords = f"Classification: {spec['Classification'].upper()}"
    return doc, kind


def apply_faults(kind, doc, spec, record, selected, fail_rng):
    """Apply a fault to each chosen test. Returns {test_id: where the fault was placed}."""
    applied, used = {}, set()
    author_faulted = False
    for test_id in selected:
        if test_id == "T05" or fail_rng.random() >= FAIL_RATE_HOLDER["rate"]:
            continue
        if test_id == "T24" and author_faulted:
            continue
        location = apply_fault(test_id, kind, doc, fail_rng, spec, used, record)
        if location:
            applied[test_id] = location
            author_faulted = author_faulted or test_id == "T08"
    return applied


FAIL_RATE_HOLDER = {"rate": 0.35}


def shingles(text, size=5):
    words = text.lower().split()
    return {tuple(words[i:i + size]) for i in range(len(words) - size + 1)}


def similarity_report(texts):
    """Largest and average Jaccard overlap of 5-word shingles between documents."""
    sets = [shingles(t) for t in texts]
    scores = []
    for (i, a), (j, b) in combinations(enumerate(sets), 2):
        union = len(a | b)
        scores.append((len(a & b) / union if union else 0.0, i, j))
    if not scores:
        return 0.0, 0.0
    return max(scores)[0], sum(s[0] for s in scores) / len(scores)


def write_outputs(out, rows, results):
    headers = ["Doc #", "Doc ID", "Document name", "File", "Format", "Classification"] + TEST_IDS
    with open(out / "matrix.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        for row in rows:
            writer.writerow([row[h] for h in headers])

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Matrix"
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for row in rows:
        sheet.append([row[h] for h in headers])
        r = sheet.max_row
        for c, test_id in enumerate(TEST_IDS, start=len(headers) - len(TEST_IDS) + 1):
            cell = sheet.cell(row=r, column=c)
            if cell.value == "Pass":
                cell.fill = PASS_FILL
            elif cell.value == "Fail":
                cell.fill = FAIL_FILL
    sheet.freeze_panes = "G2"
    sheet.column_dimensions["C"].width = 30
    sheet.column_dimensions["D"].width = 40

    summary = workbook.create_sheet("Summary")
    summary.append(["Test", "Selected", "Pass", "Fail", "Pass rate"])
    for test_id in TEST_IDS:
        column = headers.index(test_id) + 1
        values = [sheet.cell(row=r, column=column).value for r in range(2, sheet.max_row + 1)]
        selected = sum(1 for v in values if v in ("Pass", "Fail"))
        passed = sum(1 for v in values if v == "Pass")
        rate = f"{passed / selected:.0%}" if selected else "n/a"
        summary.append([test_id, selected, passed, selected - passed, rate])

    details = workbook.create_sheet("Details")
    details.append(["Doc ID", "File", "Test", "Result", "Injected fault", "Fault location", "Detail"])
    for record in results:
        for test_id, result in record["results"].items():
            details.append([record["doc_id"], record["file"], test_id,
                            "Pass" if result["passed"] else "Fail",
                            "yes" if test_id in record["fault_locations"] else "no",
                            record["fault_locations"].get(test_id, ""), result["detail"]])
    details.column_dimensions["F"].width = 80
    details.column_dimensions["G"].width = 60
    workbook.save(out / "matrix.xlsx")


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--count", type=int, default=12, help="number of documents to generate")
    parser.add_argument("--seed", type=int, default=1)
    parser.add_argument("--max-tests", type=int, default=None,
                        help="Y: the largest number of tests per document (default: all applicable)")
    parser.add_argument("--fail-rate", type=float, default=0.35,
                        help="share of selected tests that get a fault injected")
    parser.add_argument("--as-of", default="2026-12-01")
    args = parser.parse_args()
    FAIL_RATE_HOLDER["rate"] = args.fail_rate
    as_of = date.fromisoformat(args.as_of)

    out = ROOT / "output" / f"run_{args.seed}"
    if out.exists():
        shutil.rmtree(out)
    specs = load_tidp()
    rng = random.Random(args.seed)
    if args.count <= len(specs):
        order = rng.sample(specs, args.count)
    else:
        order = [specs[i % len(specs)] for i in range(args.count)]
        rng.shuffle(order)

    rows, results, texts, mismatches = [], [], [], []
    for index, spec in enumerate(order, start=1):
        doc_id = spec["Doc ID"]
        doc_rng = random.Random(f"{args.seed}-{index}-{doc_id}")
        applicable = spec["Applicable test IDs"]
        ceiling = len(applicable) if args.max_tests is None else min(args.max_tests, len(applicable))
        selected = sorted(doc_rng.sample(applicable, doc_rng.randint(0, ceiling)), key=lambda t: int(t[1:]))

        record = build_record(doc_id, doc_rng, as_of, spec)
        work = out / "work" / f"{index:02d}"
        work.mkdir(parents=True, exist_ok=True)
        doc, kind = build_document(spec, record, work)
        applied = apply_faults(kind, doc, spec, record, selected, doc_rng)
        name = output_name(spec["Output filename pattern"], record["values"], as_of)
        if "T05" in selected and doc_rng.random() < FAIL_RATE_HOLDER["rate"]:
            name = "draft_" + name
            applied["T05"] = f"File name: '{name}' (prefixed with 'draft_' so it no longer matches the pattern)"
        plain = work / name
        doc.save(plain)

        folder = out / "docs" / f"{index:02d}"
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / name
        shutil.copyfile(plain, target)

        ctx = {"model": read_model(plain), "plain": plain, "output": target, "filename": name,
               "spec": spec, "record": record, "template": spec["Template path"], "as_of": as_of}
        checks = run_checks(ctx, selected)
        texts.append(all_text(ctx["model"]))

        row = {"Doc #": index, "Doc ID": doc_id, "Document name": spec["Document name"],
               "File": f"docs/{index:02d}/{name}", "Format": kind,
               "Classification": spec["Classification"]}
        for test_id in TEST_IDS:
            row[test_id] = ("Pass" if checks[test_id]["passed"] else "Fail") if test_id in checks else NOT_SELECTED
        rows.append(row)
        results.append({"doc_id": doc_id, "file": row["File"], "selected": selected,
                        "fault_locations": applied, "results": checks})
        for test_id in selected:
            if (test_id in applied) == checks[test_id]["passed"]:
                mismatches.append(f"{row['File']} {test_id}: fault={'yes' if test_id in applied else 'no'}, "
                                  f"result={'Pass' if checks[test_id]['passed'] else 'Fail'}")
        print(f"[{index:02d}/{args.count}] {doc_id} {name}: {len(selected)} tests, {len(applied)} faults")

    out.mkdir(parents=True, exist_ok=True)
    write_outputs(out, rows, results)
    (out / "results.json").write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    top, average = similarity_report(texts)
    total_selected = sum(len(r["selected"]) for r in results)
    total_fail = sum(1 for r in results for t in r["results"].values() if not t["passed"])
    print(f"\nDocuments: {len(rows)}  tests run: {total_selected}  failed: {total_fail}")
    print(f"Fault/result mismatches: {len(mismatches)}")
    for line in mismatches[:20]:
        print("  " + line)
    print(f"Text similarity: highest {top:.3f}, average {average:.3f} (5-word shingle overlap)")
    print(f"Matrix: {out / 'matrix.xlsx'}")


if __name__ == "__main__":
    main()
