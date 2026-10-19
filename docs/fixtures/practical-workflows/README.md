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

Two desired-behavior regressions intentionally fail on the assessed revision:

```sh
bun docs/fixtures/practical-workflows/structural-overflow.regression.ts
bun docs/fixtures/practical-workflows/range-move.regression.ts
```

The first exposed silent loss of the last record during insertion; on the fixed
branch it passes because insertion rejects atomically and retains every record.
The second
exposes the current refusal to move a partial range inside a worksheet filter.
After clearing that filter, a partial aggregate-reference intersection is another
refusal. The supported full-block workaround passes:

```sh
bun docs/fixtures/practical-workflows/range-move.regression.ts --workaround
```

These explicit reproducers are outside the normal passing test gate. The fixed
insertion contract also has owning runtime/session/XLSX tests and the production
`smoke-imported-insertion.test.ts` browser regression. A nonzero exit of the
remaining range-move reproducer records its unresolved limitation.

The existing, actual Google Sheets export is reused from
`packages/xlsx/test-data/xlsx-corpus/google-sheets/class-data.xlsx`; its adjacent
`PROVENANCE.md` identifies the source and digest. Generated fixtures here must
not be described as Google Sheets exports.
