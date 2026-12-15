# Practical workflow assessment inputs

These are disposable, independently authored inputs for the [assessment](../../practical-workflow-assessment.md).
They use openpyxl 3.1.5, rather than an msheet exporter. `oracle.json` contains
independent Python totals and input sizes, not application-generated results.

| File | Data |
| --- | --- |
| `operations.xlsx` | 60 budget transactions, 60 invoices, 60 catalogue products, 80 movements, tax settings; 1,958 populated cells / 582 formulas |
| `people.xlsx` | 60 each of projects, timesheets, messy contacts, bank records and ledger entries; 2,212 cells / 548 formulas |
| `analysis.xlsx` | 120 sales and a regional/dynamic report; 993 cells / 130 formulas; used to expose insertion overflow |
| `analysis-padded.xlsx` | Same sales with one note at J161 to provide spare grid rows; 994 cells / 130 formulas; explicit workaround input |
| `contacts.csv`, `contacts.tsv` | 60 contacts, ten columns, identifiers, phone prefixes, formula-like strings, Unicode, quoted newlines, ambiguous dates and mixed types |

On the fixed branch, clear the J161 extent marker after opening
`analysis-padded.xlsx` to leave empty tail rows. Insertion now protects that
marker just like any other authored cell; the analysis browser scenario clears
it through the formula bar before testing safe insertion.

Regenerate with `python3 docs/fixtures/practical-workflows/generate.py` in an
environment with openpyxl installed. The current local desktop runtime includes
it; use the dependency loader if the system Python does not.

After one `npm run build`, run the production-only browser assessment:

```sh
bun test apps/msheet/tests/webview/practical-workflows-assessment.test.ts
```

To rerun selected families, set `MSHEET_ASSESSMENT_FAMILY` to a comma-separated
list of name fragments, for example `09-analysis,12-structure`. Output is under
`.tmp/practical-workflows/`: per-family task ledgers, assertions, canonical saved
documents, screenshots, browser configuration and actual downloads. Each family's
download directory is recreated, preventing stale exports from satisfying tests.
The harness backs up and restores all macOS pasteboard flavors. Do not run it
concurrently with other clipboard tests or copy other content during a run.

Independent inspection of actual downloaded files:

```sh
python3 docs/fixtures/practical-workflows/inspect_exports.py
```

Two desired-behavior regressions failed on the assessed revision and now pass:

```sh
bun docs/fixtures/practical-workflows/structural-overflow.regression.ts
bun docs/fixtures/practical-workflows/range-move.regression.ts
```

The first exposed silent loss of the last record during insertion; on the fixed
branch it passes because insertion rejects atomically and retains every record.
The second now completes the original Orders `F2:H2 → F4` move with its worksheet
filter intact: H4 is 10.20 and L2 becomes `SUM(H3:H62)` = 3814.89. It no longer
uses a full-block workaround. The original reproduction and the
production `smoke-partial-orders-move.test.ts` cover the actual input; focused
runtime tests cover supported edge strips and explicit rejection boundaries.

The existing, actual Google Sheets export is reused from
`packages/xlsx/test-data/xlsx-corpus/google-sheets/class-data.xlsx`; its adjacent
`PROVENANCE.md` identifies the source and digest. Generated fixtures here must
not be described as Google Sheets exports.
