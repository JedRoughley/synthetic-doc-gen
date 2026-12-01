# Document tests

Twenty-five tests to apply to every generated document before it is released. Each test is tied to the Task Information Delivery Plan (`tidp/task_information_delivery_plan.xlsx`) and, where relevant, to the template it was built from.

A document passes only when every test in its TIDP "Applicable test IDs" cell passes.

## Applicability

| Format | Applicable tests |
|---|---|
| .docx | All except T16 (24 tests). |
| .pptx | All 25 tests. |

## Summary

| ID | Test | Area | Automatable |
|---|---|---|---|
| T01 | Correct template used | Conformance | Yes |
| T02 | Template version matches | Conformance | Yes |
| T03 | Required sections or slides present, in order | Conformance | Yes |
| T04 | No unexpected sections or slides | Conformance | Yes |
| T05 | Filename matches TIDP pattern | Conformance | Yes |
| T06 | No unresolved placeholders | Completeness | Yes |
| T07 | No filler or template instruction text | Completeness | Yes |
| T08 | Required metadata fields populated | Completeness | Yes |
| T09 | No empty required sections or slides | Completeness | Yes |
| T10 | Tables have header rows and no blank cells | Completeness | Yes |
| T11 | Figures have captions and alt text | Completeness | Yes |
| T12 | Spell check passes | Language | Yes |
| T13 | No doubled words | Language | Yes |
| T14 | Glossary terms used consistently | Language | Yes |
| T15 | Readability within limits | Language | Yes |
| T16 | Slide length and speaker notes (.pptx) | Language | Yes |
| T17 | Dates valid and in order | Data | Yes |
| T18 | Totals and percentages reconcile | Data | Yes |
| T19 | Currency and units consistent | Data | Yes |
| T20 | Cross-references resolve | Data | Yes |
| T21 | Classification marking correct | Security | Yes |
| T22 | PII only where allowed; sample data is reserved | Security | Yes |
| T23 | Security classification recorded in properties | Security | Yes |
| T24 | No hidden content or template leftovers | Security | Yes |
| T25 | Opens cleanly; properties set; size within limit | Technical | Yes |

---

## Conformance

### T01 — Correct template used

- **Applies to:** all documents
- **Method:** Read the core property `identifier` (docx and pptx).
- **Pass criterion:** The value equals the TIDP Doc ID for this document (for example, `DOC-001`).
- **Automatable:** Yes

### T02 — Template version matches

- **Applies to:** all documents
- **Method:** Read the core property `version` and compare it with the TIDP "Template version" column.
- **Pass criterion:** The two values are equal.
- **Automatable:** Yes

### T03 — Required sections or slides present, in order

- **Applies to:** all documents
- **Method:** Collect the Heading 1 paragraphs (.docx) or slide titles, excluding the title slide (.pptx). Compare them with the TIDP "Required sections / slides" column.
- **Pass criterion:** Every required item is present and in the same order.
- **Automatable:** Yes

### T04 — No unexpected sections or slides

- **Applies to:** all documents
- **Method:** Flag any heading or slide title that does not appear in the TIDP "Required sections / slides" column.
- **Pass criterion:** No unexpected headings or slide titles.
- **Automatable:** Yes

### T05 — Filename matches TIDP pattern

- **Applies to:** all documents
- **Method:** Convert the TIDP "Output filename pattern" into a regular expression. Replace `YYYY`, `MM`, `DD`, `N` and `<…>` tokens with the matching character classes. Test the file name against it.
- **Pass criterion:** The name matches, and its extension equals the TIDP "Output format".
- **Automatable:** Yes

---

## Completeness

### T06 — No unresolved placeholders

- **Applies to:** all documents, including headers, footers, tables and speaker notes
- **Method:** Search every XML part of the file for `{{`, `}}`, `<<`, `>>`, `[TBD]`, `TBD`, `XXX` and `[insert`.
- **Pass criterion:** Zero matches.
- **Automatable:** Yes

### T07 — No filler or template instruction text

- **Applies to:** all documents
- **Method:** Search the text for filler phrases: `lorem ipsum`, `insert here`, `click here`, `enter text`, `sample text`, `your text`, `replace this`, `describe`. Keep the phrase list in the test runner so it can grow.
- **Pass criterion:** Zero matches.
- **Automatable:** Yes

### T08 — Required metadata fields populated

- **Applies to:** all documents
- **Method:** For each field in the Field Dictionary marked Required = Y and used by this template, check the generator's field value is non-empty (figure image fields excluded). The core property `author` must also be set.
- **Pass criterion:** No required value is empty or whitespace, and `author` is set.
- **Automatable:** Yes

### T09 — No empty required sections or slides

- **Applies to:** all documents
- **Method:** For each required section (docx) or slide body (pptx), check it has at least one non-empty paragraph or bullet below the heading.
- **Pass criterion:** Every required section or slide has content.
- **Automatable:** Yes

### T10 — Tables have header rows and no blank cells

- **Applies to:** all documents
- **Method:** Check the first row of each table is non-empty. Check every data cell is non-empty.
- **Pass criterion:** Every table has a populated header row and no blank data cells.
- **Automatable:** Yes

### T11 — Figures have captions and alt text

- **Applies to:** all documents containing images or charts
- **Method:** For each picture, check it has a description (alt text) and that a caption paragraph starting with `Figure` or `Chart` follows it.
- **Pass criterion:** Every picture has both alt text and a caption.
- **Automatable:** Yes

---

## Language

### T12 — Spell check passes

- **Applies to:** all documents
- **Method:** Extract the body text, headers, footers, tables and speaker notes. Remove email addresses, then flag any lower-case word that the spell checker (English dictionary) does not know and that is not in the project vocabulary. The project vocabulary is the words the generator writes plus the wording of the templates; sample names are also allowed. This approximates en-GB, because the English dictionary is US-leaning, so UK spellings such as "utilisation" must be in the project vocabulary.
- **Pass criterion:** Zero unknown words after the project vocabulary is applied.
- **Automatable:** Yes

### T13 — No doubled words; defined terms capitalised

- **Applies to:** all documents
- **Method:** Search for repeated words (case-insensitive, for example `the the`) in each line of text, so a heading and the paragraph under it are not treated as one run.
- **Pass criterion:** No repeated words.
- **Automatable:** Yes

### T14 — Glossary terms used consistently

- **Applies to:** all documents
- **Method:** Compare the text against the glossary in `generator/reference.py` (preferred term and the synonyms it must not use, for example "customer" and not "client"). Matching is case-insensitive and allows a plural `s`.
- **Pass criterion:** No glossary synonym appears.
- **Automatable:** Yes. Adding a term to the glossary is a manual decision.

### T15 — Readability within limits

- **Applies to:** all documents, each body paragraph of 5 words or more (tables, captions and notes excluded)
- **Method:** For each paragraph, compute the average words per sentence. For paragraphs of 40 words or more, also compute the Flesch Reading Ease score.
- **Pass criterion:** No paragraph averages more than 25 words per sentence, and no paragraph of 40 words or more scores below 40 on Flesch Reading Ease.
- **Automatable:** Yes

### T16 — Slide length and speaker notes (.pptx)

- **Applies to:** .pptx only
- **Method:** For each slide, count the words in its title and the number of bullets. Check the notes page has text.
- **Pass criterion:** Each title has 10 words or fewer, each slide has 6 bullets or fewer, and every slide has non-empty speaker notes.
- **Automatable:** Yes

---

## Data

### T17 — Dates valid and in order

- **Applies to:** all documents
- **Method:** Find all dates. Check each is ISO 8601 (`YYYY-MM-DD`) and is a real calendar date. Check `period_start` is on or before `period_end`, and `period_end` is on or before the generation date.
- **Pass criterion:** All dates are valid, ISO format, and in order.
- **Automatable:** Yes

### T18 — Totals and percentages reconcile

- **Applies to:** all documents with totals or percentage shares
- **Method:** Sum each total row and compare it with the column sum. Sum each set of percentage shares.
- **Pass criterion:** Totals equal the sum of their rows exactly. Percentage shares sum to 100 ± 0.5.
- **Automatable:** Yes

### T19 — Currency and units consistent

- **Applies to:** all documents
- **Method:** Check every money value uses £ in the form `£1,234.56`, with thousands separators. Check no foreign currency symbol or code (`$`, `€`, `USD`, `EUR`, `GBP`) appears. Check percentages use `%`.
- **Pass criterion:** Every money value is in the £ format, and no foreign currency appears.
- **Automatable:** Yes

### T20 — Cross-references resolve

- **Applies to:** all documents
- **Method:** Find every mention of `Section N`, `Figure N`, `Table N`, `Appendix X` or `slide N`, and check the target exists.
- **Pass criterion:** Every reference points to an existing item.
- **Automatable:** Yes

---

## Security

### T21 — Classification marking correct

- **Applies to:** all documents
- **Method:** For .docx, check the header text. For .pptx, check the footer text box on every slide. Both must show the company name and the TIDP "Classification" in capitals.
- **Pass criterion:** Every header or footer carries the correct classification.
- **Automatable:** Yes

### T22 — PII only where allowed; sample data is reserved

- **Applies to:** all documents
- **Method:** Search for email addresses, UK phone numbers and National Insurance numbers. Any email must use a reserved domain (`example.com`, `example.org`, `example.net`, `.test` or `.invalid`). Any personal name from the sample-name list (`generator/reference.py`) is allowed only where the TIDP "Contains PII" column is Y. If it is N, the document must contain no emails, phone numbers, National Insurance numbers or sample names.
- **Pass criterion:** All matches are reserved fake values, and personal data appears only where the TIDP allows it.
- **Automatable:** Yes. The pattern and name lists are maintained in `generator/reference.py`.

### T23 — Security classification recorded in properties

- **Applies to:** all documents
- **Method:** Read the core property `keywords`. It must be `Classification: <level>`, where the level is the TIDP "Classification" value in capitals (for example, `Classification: CONFIDENTIAL`).
- **Pass criterion:** The keywords match the TIDP classification exactly.
- **Automatable:** Yes

### T24 — No hidden content or template leftovers

- **Applies to:** all documents
- **Method:**
  - .docx: no tracked changes (`w:ins`, `w:del`), no comments part, no hidden text (`w:vanish`).
  - .pptx: no comments part and no hidden slides (`show="0"`).
  - Core property `author` must not equal the template author (`Example Co. Document Templates`).
- **Pass criterion:** None of the above is present.
- **Automatable:** Yes

---

## Technical

### T25 — Opens cleanly; properties set; size within limit

- **Applies to:** all documents
- **Method:** Open the file with python-docx, python-pptx or openpyxl. Check the core properties `title` and `subject` are non-empty. Compare the file size with the TIDP "Max file size (MB)" column.
- **Pass criterion:** The file opens without error or repair prompt, `title` and `subject` are set, and the file is no larger than the limit.
- **Automatable:** Yes
