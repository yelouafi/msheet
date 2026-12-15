# Original Pivot export repair evidence

These are the original binary exports, never Excel-repaired replacements:

| File | SHA-256 |
| --- | --- |
| original-theme-slice-unrepaired.xlsx | c19ac5ccbbf66c229fcbb7893ad192ca140db487b3b6470e1a394c51ae8a1a17 |
| baseline-099309fe-unrepaired.xlsx | 15654e20bb22b2f1de4953727a8a8f7ec3928accde7bf3e588a095cb3a8434f2 |
| current-1e74632f-unrepaired.xlsx | 5c5334b2fe3953475fa8041c56321278b58fa64c4b7a122b3cea10480ed3c224 |

All three contain the minimal one-field sum report: Amount A1, numeric 10 A2,
Report F1, manual refresh, Total=sum(Amount), fixed mediumGreen style. The first
is the retained color-theme-slice reproduction. Baseline and current were
independently regenerated on the indicated revisions. Both prompted repair in
desktop Excel 16.114; `baseline-repair.xml` and `current-repair.xml` name only
`xl/pivotCache/pivotCacheDefinition1.xml`. SDK 3.5.1 validated both, demonstrating
that schema validation alone does not catch this Office metadata defect.

`original-generating-steps.ts` preserves the exact scratch script (SHA-256
60e125c14c6ee48af0499a86ad3146514a4b051214388eabfae241ee02fc742b).
For a runnable recipe with stable package imports and a caller-chosen output,
use `generate-minimal.ts` from the repository root:

```sh
bun packages/workbook-xlsx/test-data/pivot-export-repair/generate-minimal.ts .tmp/pivot-xlsx-repair/headless-minimal.xlsx
```

Run the same recipe in a checkout of the stated baseline to reproduce its
semantics. Preserve the retained originals, rather than overwriting them with a
regenerated ZIP. The adapter test pins current's SHA and compares every ZIP part
against the fresh minimal export, permitting only the sharedItems type flags.

`original-companion-repair.xml` is separate evidence from the earlier three-Pivot
companion: it names three caches **and three views**. It is not the minimal log,
and minimal success cannot close those view repairs. Repaired diagnostic files
are comparison only and are deliberately not golden exports in this directory.
Fresh Excel type-oracle provenance lives in
`packages/xlsx/test-data/pivot-export-repair/README.md`.

Production acceptance uses the compiled app and actual UI authoring/downloads:

```sh
npm --workspace @msheet/app run build
bun test apps/msheet/tests/webview/pivot-export-repair-authoring.test.ts
```

Outputs under `.tmp/pivot-xlsx-repair/`: `production-minimal.xlsx` (10),
`production-numeric-rows.xlsx` and `production-date-rows.xlsx` (30 + 30 = 60),
matching native downloads and continued native downloads. Ordinary row-field
totals are used; no advanced numeric/date grouping is involved. The test reopens
native and XLSX files, edits source, refreshes, and checks undo/redo documents.

The root acceptance run opened all three original production downloads directly
in desktop Excel 16.114 using CUA, observed no Repair prompt, checked fields and
totals, edited the first source amount from 10 to 25, ran Refresh All, and used
Save As for the actual AFTER files below. Minimal totals changed 10 → 25;
numeric/date row reports changed 60 → 75 (groups 45 and 30). AX snapshots and
screenshots were observed during that run; automated headless tests do not prove
Excel's no-repair UI. No repaired-file substitution was used.

These exact production BEFORE/actual Excel AFTER pairs are retained unchanged:

| File | SHA-256 |
| --- | --- |
| production-minimal.xlsx | 8d4d3b0030c2d146b53bc4b42689539d89c9cfcb82c90e9dd36b3f36faabe7c3 |
| production-minimal-excel-resaved.xlsx | 64709568cead2688b103896c5ecfad8f82a7d206a4f39d79eb4ad3856b7f6d4d |
| production-numeric-rows.xlsx | 875a8989b114a4f3bd53017bf25681d1f5bedcf0f7bf0e6b0d83f4c0689ebdfd |
| production-numeric-rows-excel-resaved.xlsx | 9ed020671ca464de0bc7e2b82ca0b097d7aade196958d33ecaa1e225f17cf978 |
| production-date-rows.xlsx | 1ee90e155e142d585f60f2e8a7036544b0391b4f18a6cf22a46842c89bcc4926 |
| production-date-rows-excel-resaved.xlsx | 831ca73e25f00b3f5e4db3eec64a6e0f09e3b619a411120aa2f6e5ef6a057ab3 |

The adapter regression pins these hashes, imports actual AFTER fields, source 25
and totals 25 / 75 / 75, then edits to 40 and manually refreshes to 40 / 90 / 90,
with native round trips and undo/redo. Production browser continuation defaults
to these retained AFTER fixtures:

```sh
bun test apps/msheet/tests/webview/pivot-export-repair-excel-continuation.test.ts
```

For a fresh desktop run, override `MSHEET_PIVOT_MINIMAL_AFTER`,
`MSHEET_PIVOT_NUMERIC_AFTER` and `MSHEET_PIVOT_DATE_AFTER` with absolute paths.
Missing files fail. The browser continuation edits to 40, refreshes, checks
history, then saves and reopens native documents. The root also opened the fresh
ordinary two-row/two-measure companion without repair and changed source Sales
10 → 25; Refresh All changed Sales 70 → 85 while Units remained 10. This is
bounded acceptance for those verified shapes, not advanced numeric/date source
grouping, all Pivot features, theme/table controls, or human UX review.

`fixed-style-companion-document.json` is the original retained authoring document
from the color-theme companion, with an explicit UTC evaluation offset for the
current native schema (SHA-256
`93afd8a89223a5181c14436fd9e11bf915c6c5c00aa4f58ba64b82f71a54b305`).
It has three ordinary reports with two row fields and two measures, subtotals
off, and lightGreen/mediumGreen/none styles. The adapter test pins the three
complete view parts and checks all-off/mixed subtotal round trips. A fresh
headless export for desktop acceptance is `.tmp/pivot-xlsx-repair/fresh-companion.xlsx`;
it is serialized directly from the retained document, not from repaired input.
Independent Excel row/column/page subtotal references live beside the standalone
type oracle. Generic empty shared-item lists have headless count coverage only;
no independent desktop zero-item acceptance is claimed.
