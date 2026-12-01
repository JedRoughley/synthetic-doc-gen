# doc_gen

Sample business templates, the Task Information Delivery Plan (TIDP) and the document test catalogue. These are the foundations for the synthetic document generator.

All companies, people, vendors and figures are fictional. The sample company is **Example Co.**

## Layout

```
doc_gen/
  README.md
  tools/
    build_templates.py                    builds every template and the TIDP
  templates/
    reports/
      monthly_operations_report.docx      DOC-001
      project_status_report.docx          DOC-002
    presentations/
      executive_briefing.pptx             DOC-003
      quarterly_business_review.pptx      DOC-004
    reviews/
      annual_performance_review.docx      DOC-005
      vendor_contract_review.docx         DOC-006
  tidp/
    task_information_delivery_plan.xlsx   TIDP, Field Dictionary and About sheets
  tests/
    document_tests.md                     T01–T25
```

## Documents

| Doc ID | Document | Format | Classification | PII |
|---|---|---|---|---|
| DOC-001 | Monthly Operations Report | .docx | Internal | N |
| DOC-002 | Project Status Report | .docx | Internal | N |
| DOC-003 | Executive Briefing | .pptx | Confidential | N |
| DOC-004 | Quarterly Business Review | .pptx | Confidential | N |
| DOC-005 | Annual Performance Review | .docx | Restricted | Y |
| DOC-006 | Vendor Contract Review | .docx | Confidential | N |

The security classification is recorded in each TIDP row, in the document header or footer, and in the document's `keywords` property. Nothing is encrypted.

The TIDP has 100 rows. Each is one of the six base documents for one of 25 business units, so no two rows share both. The TIDP has the full metadata for each row: business unit, audience, owner, recipients, frequency, due rule, handling, retention, required sections, and applicable test IDs.

## Placeholders

Templates use `{{field_name}}` tokens (snake_case). The generator replaces each one with a value.

The **Field Dictionary** sheet in the TIDP lists every field, its type, whether it is required, and which templates use it. Types are inferred from the field name by the build script:

- `_pct` → percent
- `_date`, `_due`, `period_start`, `period_end` → date
- `_count`, `_score` → integer
- `budget_*`, `revenue_*`, `annual_value*`, `contract_value` → currency
- everything else → text

## Branding

The look is set in the `Brand` block at the top of `tools/build_templates.py`: the primary and accent colours, the text and muted greys, the Calibri font, and the classification colours used in headers and footers. The company name appears as text (`Example Co.`, shown in capitals by formatting), so there is no logo file. To add a logo, place an image on the Word cover in `new_docx` or on the title slide in `add_title_slide`.

## Rebuilding

Requires Python 3 with `python-docx`, `python-pptx` and `openpyxl`:

```
python -m pip install python-docx python-pptx openpyxl
python tools/build_templates.py
```

Each run overwrites the templates and the TIDP. Make changes in `tools/build_templates.py`, not in the output files.

## Testing

Each generated document is checked against the tests in `tests/document_tests.md`. A document passes only when every test in its TIDP "Applicable test IDs" cell passes.

## Generator

`generator/` builds synthetic engineering documents from the templates and checks them. Run it from the `doc_gen` folder:

```
python generator/pipeline.py --count 12 --seed 7
```

| Option | Meaning |
|---|---|
| `--count N` | number of documents to generate, sampled without repeats from the 100 TIDP rows |
| `--max-tests Y` | largest number of tests picked for one document (default: all applicable). Each document gets between 0 and Y tests |
| `--fail-rate` | share of the selected tests that get a fault injected (default 0.35) |
| `--seed` | makes the run repeatable |
| `--as-of` | the date the documents are prepared on (default 2026-12-01) |

Each run writes to `output/run_<seed>/`:

- `docs/NN/` the documents
- `matrix.xlsx` and `matrix.csv`: documents by tests, with Pass, Fail or `-` (not selected). The Summary sheet gives pass rates per test. The Details sheet gives the reason for each result and, for each injected fault, where it was placed (section or slide, and the element changed)
- `results.json` the full check output
- `work/NN/` the working copies and chart images

The pass/fail results come from the checks, not from the faults. The run reports any test where the injected fault and the check result disagree. A clean run reports zero.

How the pieces fit:

| File | Role |
|---|---|
| `pipeline.py` | selects documents and tests, injects faults, saves, runs checks, writes the matrix |
| `records.py`, `records_*.py`, `content.py` | write the field values, sentences, tables and charts for each document |
| `render_docx.py`, `render_pptx.py`, `charts.py` | fill the templates and add the tables and charts |
| `faults.py` | breaks one thing per test, so that test should fail |
| `checks.py` | the 25 tests |
| `model.py` | reads a Word or PowerPoint file into one structure for the checks |
| `reference.py` | glossary, sample names, reserved email domains |

The sentence banks and the project vocabulary are in `content.py`. Their words are accepted by the spell check (T12).

## Not yet included

- The spell check (T12) approximates en-GB with the English dictionary plus the project vocabulary. See `tests/document_tests.md`.
