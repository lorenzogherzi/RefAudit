# RefAudit

`refaudit.py` analyzes square- and round-bracketed numbered references in
scientific DOCX manuscripts. It reports:

- citation sequence errors;
- repeated citations and duplicates inside a citation group;
- citations missing from the bibliography;
- bibliography entries that are not cited;
- duplicate, missing, or out-of-order bibliography numbers;
- exactly duplicated bibliography entries and repeated DOI values;
- descending citation ranges that need manual review.

It can create structured Excel and Word reports and can optionally create a
renumbered copy in first-citation order.

## Safety

- The original DOCX is opened for analysis and is never saved.
- Modification only happens when an explicit `--output` path is provided.
- An output path that resolves to the input file is always rejected, including
  when `--force` is used.
- Existing output files are rejected unless `--force` is explicit.
- The corrected document is written to a temporary file and atomically moved
  into place.
- Citation edits retain unaffected Word runs; bibliography blocks are moved
  rather than recreated, preserving formatting whenever possible.
- Tests use only synthetic, anonymous manuscripts. Do not add real patient data
  or non-anonymized manuscripts to this repository.

## Supported manuscript convention

The reference section heading may be `References`, `Reference`,
`Bibliography`, `Bibliografia`, `Referenze`, or `Références`. In-text citations
may use square or round brackets, for example `[1]`, `[1, 3]`, `[2-5]`, `(1)`,
or `(2-5)`. Ranges are expanded in reports: `[1,2-5]` becomes
`[1,2,3,4,5]`. A single parenthesized year such as `(2024)` is ignored to
reduce false positives.
Bibliography entries may start with `[1]`, `1.`, `1)`, or `1 `.

The audit reads citations in ordinary paragraphs and tables in the main
document body. Word footnotes, endnotes, comments, text boxes, and field-code
citations are not currently analyzed.

## Install

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

## Analyze without modifying the DOCX

```bash
python refaudit.py manuscript.docx
```

Write a machine-readable report:

```bash
python refaudit.py manuscript.docx --json-report audit.json
```

Create the structured Excel and Word reports:

```bash
python refaudit.py manuscript.docx \
  --xlsx-report manuscript_audit.xlsx \
  --word-report manuscript_audit.docx
```

The workbook contains separate sheets for the summary, recognized references,
unique bibliography references, missing/unmatched references, first-appearance
order, citation frequency, renumbering plan, and every expanded citation group.
The Word report presents the same analysis as formatted tables.

Return exit status `1` when inconsistencies are found, which is useful in CI:

```bash
python refaudit.py manuscript.docx --fail-on-issues
```

## Create a corrected copy

The output path is mandatory for document modification:

```bash
python refaudit.py manuscript.docx --output manuscript_corrected.docx
```

The correction:

1. numbers references by first appearance in the manuscript;
2. expands ranges and writes citation groups as sorted, unique numbers while
   preserving square or round delimiters;
3. merges bibliography entries whose text is exactly identical, keeping the
   number cited first and mapping every duplicate citation to it;
4. moves cited bibliography entries into citation order;
5. keeps uncited entries at the end in their original relative order.

Exact-duplicate matching is deliberately conservative: RefAudit ignores only
the leading bibliography number and whitespace differences. Capitalization,
punctuation, accents, DOI text, and all other characters must match. The audit
reports the retained and removed numbers; duplicate entries are removed only
from an explicitly requested corrected copy, never from the source DOCX.

Automatic correction stops when the mapping would be ambiguous or unsafe, such
as duplicate bibliography numbers, cited-but-missing entries, or descending
ranges. Review the audit and fix those cases manually first.

Generate every available output in one command:

```bash
python refaudit.py manuscript.docx \
  --output manuscript_corrected.docx \
  --json-report manuscript_audit.json \
  --xlsx-report manuscript_audit.xlsx \
  --word-report manuscript_audit.docx
```

`--force` may replace an existing output copy or report, but can never authorize
overwriting the input manuscript.

## Test

```bash
python -m unittest discover -s tests -v
```

The test suite creates anonymous synthetic DOCX files in temporary directories
and verifies both the audit and the non-overwrite guarantees.
