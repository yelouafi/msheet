# Known gaps: spreadsheet workflows, formulas and conditional formatting

Originally consolidated from `FORMULA_GAP_REPORT.md` (April 2026), its
conformity-audit batches and `COND_FORMAT_GAP_REPORT.md`; removed from the tree
but present at commit `06018fb6`. **Reconciled against the code on 2026-10-09 (registry presence plus evaluating each semantic claim)**:
the April report listed items that have since been implemented, and those are
dropped here. The formula function registry in the full preset is the
source of truth for what exists — this file records only what is *missing or
deliberately different*. Re-verify an item against the registry/tests before
scheduling work on it.

## Worksheet views

- Per-sheet XLSX view mode (`pageLayout`/`pageBreakPreview`) is not imported;
  worksheet view mode remains an app-global preference. A file saved in Page
  Layout is exported with its imported Normal-view zoom in a Normal sheet view.
- Per-sheet `showRowColHeaders` is not imported; headings remain app-global.
- XLSX `topLeftCell`, selections and the active cell are not imported.
- The UI does not yet show the stored per-sheet zoom; it still
  uses the existing global view zoom.

## Near-zero cancellation

NZ-1 implements the [root `+` / `-` rule](../packages/formula/README.md#near-zero-cancellation)
for cells, arrays and defined names, with stored positive-zero results. A name's
value is consistent across cell, reference, conditional-formatting and
validation readers. Excel 16.115.2 Mac probes on 2026-12-16 confirm the strict
threshold and that binade straddles use the **maximum operand** exponent.

- NZ-2 implements final-step cancellation in SUM, SUBTOTAL(9/109) and
  AGGREGATE(9, ...), using the last collected numeric value in argument/row-major
  range order. Skipped blanks and referenced text are not steps. SUMIF(S) and
  SUMPRODUCT do not snap (probed for SUMIF and SUMPRODUCT; SUMIFS inferred).
  SUBTOTAL 109 follows 9 (inferred). AVERAGE, AVERAGEIF(S) and PERCENTOF remain
  unchanged (unprobed).
- Excel comparison tolerance is separate: comparing a cell
  containing `0.3` with one containing `=0.1+0.2` yields TRUE in Excel; msheet
  still compares their exact numeric values.
- Legacy XLSX `@(...)` lowering of array-shaped roots does not snap: the
  outermost operation is implicit intersection rather than binary arithmetic.
- CF/DV **rule formulas** and LAMBDA bodies keep their previous behavior for
  NZ-1's arithmetic-root rule only. SUM inside them intrinsically snaps its
  last numeric addition under NZ-2. Defined-name expressions read by CF/DV do
  use their own root rule. Calculated pivot formulas and pivot/status-bar sums
  remain unprobed and unchanged.

## Practical workflow blockers

The [public real-workbook rehearsal](practical-workflow-assessment.md#public-real-workbook-rehearsal-at-current-rust)
on `89a13d3e` found two concrete blockers:

- **Resolved on 2026-10-20:** some black theme-font amounts in the published
  Stanton-under-Bardon Q1 report imported as white on white. SpreadsheetML
  numeric slots now resolve against the source palette with their correct
  dark/light ordering; named chart colors retain their separate convention.
  C5/E6 are readable in production and remain black through native/XLSX reopen
  and an actual Excel 16.114 direct-open check. [Workbook color themes now retain
  genuine font/fill/border links](../packages/workbook-xlsx/README.md#workbook-color-links);
  intentional white text and diagnostics remain, and existing native RGB is not
  heuristically repaired. Reimport the untouched source to obtain corrected colors.
- **Resolved on 2026-10-20:** Excel required repair of that workbook's edited XLSX
  export because core normalization removed an escaped trailing space from a
  custom number format. Nonempty format source now survives verbatim through
  native/XLSX exchange. A fresh production export opens directly in Excel 16.114
  and recalculates a further edit correctly. The exact original and failing
  download remain [regression fixtures](../packages/workbook-xlsx/README.md#quarterly-report-regression-input).

The rehearsal's imported-extent insertion limitation is addressed by sparse
whole-axis growth. Headless and production-browser regressions preserve every
Reigate record and its footer through row/column insertion, exact history,
native/XLSX reopening and continued edits. The original Sales insertion route,
actual hard-limit rejection and earlier Operations structural cases also pass
in the production browser. Human usability evaluation remains pending.

The [broader assessment](practical-workflow-assessment.md) originally exposed
silent insertion overflow. Whole-row, whole-column and table insertion now grows
the affected axis by N up to the worksheet hard limit, including with a blank tail.
Authored cells, including blank formatting, notes and hyperlinks, cannot be pushed
off the hard bound; rejection retains document, selection and history. At MAX,
safe blank tails permit insertion while full-axis metadata clips. Deletion keeps
dimensions. Partial shifts and insertion after the final coordinate retain their
existing restrictions; no import padding is required.

Partial range moves inside worksheet filters or partially intersecting aggregate
references remain refused. Their messages explain filter-region removal and recutting,
or moving the complete referenced range where possible; other restrictions may still
apply. The original Orders full-block workaround remains verified. The ten-column
CSV preview overflow is resolved: scrolling
stays inside the preview and controls remain reachable at 1440px and 900px widths,
with native pointer/keyboard coverage. The report preserves both historical
reproductions and their current status.

The three blockers from the small-workbook assessment — CSV import interpretation,
LET and HYPERLINK — are resolved at `0a139633`. The phase-close integration pass
checks them together across editing, recalc, history, native/XLSX files and browser
persistence. It found no further production correctness defect in these paths.

CSV/TSV imports now offer per-column Automatic/Text choices and an all-text
option. Text stores exact field strings, including identifiers, phone prefixes,
long numbers and formula-like text. Automatic converts numbers, dates and
booleans; formula execution requires a separate explicit opt-in and never
changes Text columns. The retained contacts/Types fixtures cover import,
undo/redo, native save/reopen and CSV reimport with the selected text columns.
CSV itself carries no column types, so users must select those Text columns
again when importing a new CSV file.

LET is supported by the existing interpreter, including sequential lexical
bindings, nested scopes, arrays and error-valued bindings. Unused bindings are
not forced; a binding is evaluated once on first use in its preceding scope.
The readiness LET control now returns `6`, with additional sequential, nested
and array examples. Native saves preserve it losslessly; XLSX uses Excel's
`_xlfn.LET` / `_xlpm.` parameter spelling.

HYPERLINK now returns ordinary scalar or array labels and supports HTTP/HTTPS
and `#` workbook references through the existing link navigation UI. IF selects
one result; LET caches the label and destination together. Changing a referenced
target updates navigation even when the label stays identical. Manual link
editing/removal is disabled for formula-owned destinations; edit the formula
instead. Native saves retain calculated destinations; XLSX saves the formula
without freezing its destination into a manual hyperlink annotation.

Desktop file paths, network shares, external-workbook/file openers and email
formula destinations are unsupported. Unsafe or unsupported targets retain their
ordinary label value but cannot navigate. Calculation never opens or fetches a
link; navigation requires the existing modified click or Open Link command.

See [the small-workbook browser assessment](e2e-testing.md#small-workbook-workflow-assessment)
for retained fixtures, reproducible workflows and validation limits. The separate
unresolved WebKit observation remains in [performance.md](performance.md).
Library workbooks restore their active sheet and each sheet's selection and
scroll position on switching and browser startup. This is best-effort local view
state keyed by workbook/sheet IDs, separate from native/XLSX content. See the
[working-position contract](#local-working-position) below. Capacity, full
release/external-application acceptance and performance gates remain outside
this integration assessment; no compiler, storage or scheduler experiment is implied.

## Passwordless worksheet protection

**Passwordless protection authoring supported:** Protect/Unprotect Sheet and Cell
locking are available through the toolbar, menus and command finder. Unlock input
cells before protecting the sheet; formula cells remain locked by default. The
cell-locking dialog reports Locked, Unlocked or Mixed using unique merge anchors,
including blank cells. A bounded read failure reports an unavailable summary.
Locking takes effect when sheet protection is enabled. This prevents accidental
edits: anyone can deliberately unprotect a passwordless sheet.

Session guards the captured sheet, selection and revision. Protect, Unprotect and
cell-lock changes use existing runtime commands, each with one undo step; Cancel
changes nothing. A protected policy must be deliberately removed before changing
permissions or locking, including when Format cells is allowed. Values, formulas,
formatting outside the lock patch, notes, hyperlinks and threaded data are retained.
Typing, formula-bar commits, text/rich paste, fill, clear, formatting and structural
commands retain runtime enforcement. A paste crossing protected cells rejects
atomically without changing content or history. Notes remain readable; changing
them requires Edit objects and notes.

Twelve permission controls configure cell/row/column formatting, row/column
insertion and deletion, hyperlinks, sorting, AutoFilter criteria, PivotTables and
objects/notes. Filtering and sorting have independent header-menu availability:
AutoFilter permits value, condition and color criteria on an existing table or
range filter, including its first criterion and clearing criteria. Empty visible
table filters count as existing even without retained criteria. It does not permit
creating/removing a filter or changing its coverage. Protected Filter by Cell in
the cell context menu and the toolbar's filter-removal control remain unavailable.

Sorting requires Sort permission and every data-body cell to be editable, including
blank cells, off-key columns and filtered-out rows. Open editable ranges qualify;
password-gated ranges do not. Header sorts explicitly target the body, excluding
headers and totals. This is the existing app runtime operation; Excel's quicksort
from a locked header instead rejects its different selection route. A bounded
snapshot query shares runtime lock enforcement; exceeding its read budget disables
sorting with an explanation. Other sort guards are still checked at execution.
Independent value/color sort and filter controls, including auto-apply, cannot
bypass these policies; queued commands recheck current protection.

Deletion still needs the full band editable, and hyperlinks need an editable
destination. **Separate boundaries:** selection restrictions and scenario editing
are not enforced and are not offered. Imported policy fields remain preserved.

**Password verification/creation absent:** imported legacy/modern verifiers and
editable-range policies survive native/XLSX persistence unchanged. The status
dialog explains unsupported verification and disables Unprotect for such sheets;
no password field or silent removal is offered. Imported open ranges can permit
edits despite Locked status; password-gated ranges remain closed. Editable-range
authoring/grants are not configured here. Explicitly unprotecting a passwordless
sheet removes its protection policy, including range grants, with an explanation;
cell locks remain. Workbook encryption and threaded-comment collaboration are
separate features. Production-browser template and fresh-export Excel keyboard
checks are described in [the browser guide](e2e-testing.md#passwordless-protection).

## Ordinary cell notes

**Fully usable for ordinary single-author notes:** discover red corner indicators,
read imported notes (including notes on blank cells), and add/edit/delete through
the cell context menu or command finder. Keyboard context-menu navigation and a
focus-contained dialog expose note content without hovering; closing/cancelling
returns to the grid. Text is multiline plain text, including HTML-looking strings
and URLs; it is never interpreted or automatically opened.

Edits affect only the active merged cell's note. Each change creates one undo step;
cancelling a draft changes nothing. Existing author information is read-only and
preserved exactly. New authors default to editable “msheet” and must be nonblank.
Empty text remains a note with an indicator; Delete explicitly removes it. Stale
dialog targets reject and retain the draft. Existing worksheet protection applies:
notes remain readable, while changing them requires the existing edit-objects
permission. Notes use the established copy/paste, cut/move, sort and row/column
policies, including their rejection boundaries, native persistence and XLSX mapping.

**Separate/absent:** threaded-comment authoring, replies, resolution, mentions and
collaboration. A thread-only cell explicitly rejects Add Note in this slice;
thread text is never converted into a note. A pre-existing ordinary note alongside
a thread can be edited/deleted without changing the thread. This does not establish
Excel acceptance of same-cell note/thread coexistence. XLSX rich-note formatting
and VML presentation retain the existing normalization diagnostics; the editor
exposes plain text. Note printing and hover popovers are outside this UI slice.

## Local working position

**Fully usable in the same browser library:** active sheet, per-sheet active cell
and selection, scroll offsets and split-pane scroll/activation. Restoration uses
stable IDs, survives renaming, drops deleted sheets, falls back from hidden sheets,
and clamps selections and scroll offsets against current dimensions/viewport.
Initial restoration waits for measurable grid geometry; subsequent navigation and
editing reveal their target normally, including after a temporarily hidden grid.

The app stores a separate versioned localStorage record per library workbook,
coalescing changes into fixed 500 ms windows and flushing at switches, disposal,
page hiding and unload. Records exceeding 262,144 characters are skipped; missing,
corrupt or unavailable storage falls back safely. A browser crash can lose the
latest unflushed position. New/imported/duplicated/save-as-new workbooks start
fresh; downloads and exchange with other browsers/apps do not carry local view
state. Unfinished edits, clipboard contents and dialogs are not restored.

Navigation does not mutate workbook content, append undo entries, recalculate or
rewrite its saved bytes. Library switching retains the existing policy of loading
a new session (including normal load calculation and fresh history); position
restoration adds no content operation. Session owns validated navigation memory;
renderer owns scroll/pane geometry; the app owns storage and lifecycle timing.

## Workbook files

Workbooks live in this browser's library; disk files are imports and downloads,
except a .msheet file linked through File System Access (Chromium).

- Save flushes the browser copy. For a linked .msheet file it then also writes
  the stored current version to that file (autosave never does); elsewhere it
  writes no disk file. Save as downloads XLSX, CSV and TSV and leaves the
  library workbook unchanged.
- Where File System Access exists, a .msheet file is linked when Open… picks it,
  when it is dropped with a file handle, and when Save as saves to it through
  the save picker (XLSX and CSV are never linked: those saves are lossy). Save
  as links only when the browser copy is saved and current; otherwise (a failed
  browser save, another tab's newer version) it writes a copy of this tab's
  content and links nothing. A picker that fails other than by being cancelled
  is not used again until the page reloads (Open… then uses the file input,
  Save as downloads).
- Reopening a file and choosing "Open saved copy" relinks the saved copy to
  that file; unless the file's bytes are the stored version, the first Save
  asks before overwriting it. The stored copy is msheet's own encoding of the
  opened file, so a file msheet did not write is usually asked about too. A moved or deleted linked file can be
  unlinked from the Save failure notice. Two entries linked to the same file
  are not detected.
- Each link has an identity. A tab writes, updates or unlinks only the link it
  loaded: when another tab linked the workbook to another file, Save writes
  nothing, names the new file and saves to it on the next Save.
- A linked file is written only from the stored version: a stale tab or a
  failed browser save refuses, and the file keeps what it held. A file changed
  on disk since msheet last read or wrote it (size or last-modified time) is
  overwritten only after the user confirms. A failed write leaves the original
  file intact and the edit committed in the browser. Real Chromium behaviour
  (permission prompts, the swap-file commit) is exercised only by a fake in
  tests.
- Opening a disk file creates a browser copy. Opening the same file again is
  detected by file name (case-insensitive); size and last-modified time only
  choose the wording of the question.
- Make a copy drops the source-file information and the file link.
- Version history (File > Version history…) keeps snapshots of the stored
  native bytes in this browser: on Save when the saved version differs from
  the newest snapshot, and on autosave when the newest snapshot is at least 10
  minutes old and holds another version. Per workbook it keeps the newest 20
  and at most 50 MB, dropping the oldest first (the newest is always kept,
  even alone above the cap). Snapshots are deleted with the workbook and are
  not copied by Make a copy, Save as new or a replacing open. A snapshot
  failure never fails a save: a full quota drops the oldest snapshot and
  retries once, then a warning says the version was not kept. Free space is
  not checked before writing.
- Restoring a version first checks that it opens under the current workbook
  name (or no name); a version with a sheet of that name is refused. It is
  then saved as the workbook's next version in one transaction with a "Before
  restore" version of the current content (unless the newest snapshot already
  holds it): both are stored or neither. It reopens with undo history cleared;
  the id, source and file link stay (a linked file then no longer holds the
  current version until the next Save). A tab that another tab saved since
  refuses to restore. Restoring may prune the oldest snapshot, even the one
  restored. "Open as copy" makes a new workbook with no link and no history.
  Replacing a saved copy from the reopen question deletes its history; the
  question says so, also when the history cannot be read.
- A CSV or TSV picked through Open… goes to the import preview and adds a sheet
  to the current workbook.
- The same workbook open in two tabs only shows a warning (Web Locks; no warning
  where they are unavailable). The versioned save remains the guard: a stale
  tab's save fails rather than overwrites.
- F12 is not bound to Save as (browsers keep it for developer tools).

## Loading and calculation limits (M1 S4)

Each cell formula has its own calculation limits. Exceeding them shows `#CALC!`
live, on import and on load; the total cost of formulas never refuses an edit.
Strict loading accepts a recorded `#CALC!` that agrees with recomputation, and
the load report's `resourceErrors` count is informational. Only work outside one
formula's own scope refuses a command with `calculationLimit`.

Remaining gaps, owner-deferred to M3:

- Limits outside a cell formula can still reject a load: one PivotTable calculation,
  static dependency ordering (`maxDependencyEdges`), nesting deeper than
  `maxDynamicDepth`, and defined-name/GETPIVOTDATA resolution.
- `maxDynamicDepth` depends on evaluation order. A live commit can produce a
  document that strict validation rejects; autosave then fails repeatedly while
  the edit stays committed.
- Long recalculations have no time budget or cancel until M3.

## Native file capacity (M1 encoding)

Native v3 compacts cell lists; large non-cell payloads, including manual Pivot
source snapshots and `automaticRows`, remain plain JSON and are outside M1's
capacity scope (owner Q2). Native files are gzip-compressed v3 JSON, with a
default 64 MiB compressed file cap and a 256 MiB decompressed document cap.
Export checks the document cap before compression; import aborts streaming
decompression when it crosses that cap. A large snapshot can exceed either cap
even when the cell profile fits. IndexedDB stores opaque Uint8Array native
bytes and is required; there is no localStorage fallback. Clipboard envelopes
remain JSON text, with compression explicitly outside this slice. The save fails loudly, the successful edit
stays committed, and the host reports failure and allows retry. Committed edits
save and strictly reopen one million typical cells and 500,000 all-formula cells at the default Node heap. Browser capacity and
one million all-formula cells remain M3-deferred.

## XLSX limits

- A worksheet XML part over 1,000,000 XML tokens (roughly 150k formula cells with cached values) is rejected on import.
- Number-format source and literal whitespace survive native/XLSX persistence
  and display interpretation. The quarterly-report escaped trailing space no
  longer renders as a backslash. Width-dependent `*x` accounting/leader fill is
  supported in canvas and print, including single-line wrap and centre-across
  runs. Multiline content ignores fill (unprobed). A merged fill split by a column
  page break shows its slice on each page; non-fill merged text appears only on
  the anchor page. Print fill uses scaled canvas padding and indent, while
  non-fill print text uses fixed 1 mm padding and ignores indent. Excel's `####`
  for numbers wider than the cell is still missing, including fill cells. Increase/Decrease
  Decimal preserving fill is a separate follow-up; general Excel number-format
  display parity remains incomplete.
- Exported XLSX pivot cache field names for numeric source headers stay canonical
  (`1e20`). Excel likely writes `1E+20`; that Excel output is unprobed.

## Number text outside formula coercion

Formula number-to-text coercion uses Excel's 20-character shape with a dot decimal
separator. These separate paths retain their earlier output pending later slices:

- Data-validation text-length rules still use canonical numeric text in
  `data-validation/src/index.ts` and `workbook-runtime/src/features/data-validation-check.ts`.
- Complex-number output still uses JavaScript `String(x)` in
  `formula-pack-engineering/src/engineering-complex-core.ts`.
- Formula source text (`formula-language/src/cell-source.ts` and generated
  GETPIVOTDATA references) still emits canonical numbers such as `1e-7`;
  formula source text needs its own later slice.

## Formula coverage

Sheet-name quoting still differs across formula source serialization and find
labels. Excel 16.114.1 loc17 (2026-11-04) leaves `Données` and `a.b` unquoted
and quotes `A1` and `R1C1`. ADDRESS follows that probe, but
`formula-language/src/sheet-names.ts` quotes `Données` and `a.b` and leaves
`A1` and `R1C1` unquoted; `workbook-runtime/src/read-find-cells.ts` quotes
`Données` and leaves `A1` and `R1C1` unquoted. The other loc17 names
(`_x`, `x`, `O'Brien`, `a-b`, `a b`, `2024`, `2.5`, `1E+20`) agree across
all three paths, including doubling embedded apostrophes.

Verified absent from the full-preset registry (2026-10-09):

- **Lookup/reference:** `GROUPBY`, `PIVOTBY`, `RTD`
- **Formula language:** dynamic spill references and bounded implicit intersection
  `@` are supported as described below. French error names such as `#VALEUR!`
  remain unsupported both as typed literals and in formulas. Typed
  `#GETTING_DATA` remains text, where Excel stores an error value.
- **Statistical:** `AVERAGE.WEIGHTED`, `MARGINOFERROR`
- **Information:** `CELL`, `INFO`, `ISDATE`, `ISEMAIL`, `ISOMITTED`, `SHEETS`, `STOCKHISTORY`
- **Engineering:** `IMLOG`
- **Array:** `ARRAYFORMULA`, `SORTN`
- **Conversion (Sheets-only):** `PERCENT`, `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT`
- **Text (Sheets-only):** `JOIN`, `SPLIT`, `TRANSLATE`
- **Web/external (none implemented):** `AI`, `DETECTLANGUAGE`, `ENCODEURL`, `FILTERXML`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `IMAGE`, `IMPORTDATA`, `IMPORTFEED`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `ISURL`, `QUERY`, `SPARKLINE`, `WEBSERVICE`

`AREAS`, `AGGREGATE` (function_num 1-19, with hidden/filtered-row handling via
`isRowManuallyHidden`/`isRowFiltered`) and `SUBTOTAL` are implemented. Whether
`SUBTOTAL`/`AGGREGATE` nested-aggregate exclusion matches Excel in every case has
not been re-audited.

### Dynamic spill references: authoring and exchange

The common `SEQUENCE`/`FILTER` → `SUM(A1#)`, `ROWS(A1#)` and chained dynamic
report workflow is **fully usable** through formula entry. `#` returns the
current reference, including two-dimensional spills; it is not a fixed range
or a value-only substitution. Growth/shrink with an unchanged first value,
formula appearance/replacement, blocked spills and unblocking update dependents.
Relative/absolute and cross-sheet references, IF/LET bindings, reference-returning
LAMBDA calls, formula-defined names, copy/fill, axis edits, rename and history
use the existing calculation and edit paths. Scalar, error and blocked formula
anchors resolve to singleton references; literals, blanks, children and multi-area
operands return `#REF!`, following local Excel 16.114 probes (2026-10-20).

Native persistence is lossless. XLSX uses Excel's `_xlfn.ANCHORARRAY` encoding,
retaining live semantics on reopen. Focused owning-layer tests and the production
browser regression `smoke-spill-references.test.ts` cover editing, obstruction,
history, both file formats and continued editing. A fresh browser export also
opened and recalculated in Excel 16.114: source size 3 → 5 changed sum 6 → 15,
rows 3 → 5 and the chained report total 60 → 150.

Composition is **partial** at the wider reference-language level: whitespace
intersection and external-workbook spill links remain unsupported; implicit
intersection `@` is supported within the bounded scope below. Non-reference operands produce formula
errors rather than Excel's entry dialog. Closed external workbooks, Google Sheets
and other spreadsheet applications are **unverified**. The evaluator uses its
existing compiler fallback for `#`; compiled execution and performance changes
are outside this capability.

### Implicit intersection: bounded authoring and exchange

Explicit prefix `@` is **partial** overall. Formula entry supports the common
contiguous-reference and value-array cases: references select the formula's row
and/or column (including cross-sheet two-dimensional references), while array
values select top-left. A singleton reference works at any position. No matching
position and unions produce `#VALUE!`. Selected blanks display as zero while
retaining blank-reference identity for consumers such as `COUNTBLANK`; selected
errors propagate without selecting errors elsewhere in the range. `ROW`, `ISREF`
and colon compositions retain the selected singleton reference.

Scalar-condition IF branches, LET bindings, LAMBDA calls and formula-defined
names retain reference intent. `@A1#` follows live spill size, including singleton,
blocked and recovered spills. Relative/absolute references, copy/fill, row/column
edits, sheet rename, undo/redo and native persistence use existing paths. Owning
headless tests cover these cases and validation/conditional-format coordinates;
`smoke-implicit-intersection.test.ts` covers production formula entry, resize,
obstruction/recovery, history, native/XLSX reopen and continued editing.
`smoke-selected-reference-read.test.ts` additionally covers the Source/Report
feedback regression, genuine-cycle recovery and both reopen routes in production.

XLSX explicitly encodes `@` as `_xlfn.SINGLE` and imports that reserved spelling
without rewriting structured `[@Column]`, quoted data or a user callable named
`SINGLE`. A fresh browser export is checked in Excel, including recalculation
after editing. Native saves retain the authored syntax losslessly.

Selected-reference reads now close the Source/Report false cycle: Source A1=10,
A2=Report!D1 and Report D1=`@Source!A1:A3` produce 10, including name/IF/LET/LAMBDA
compositions. Only the selected cell is consumed; bounds, branch/name resolution
and live spill shape keep their dependencies. ROW/ISREF inspect selected bounds
without materializing their values; branch/spill identification still reads its
inputs. Actual array computations still evaluate their full inputs and
genuine selected or spill-computation cycles still fail. Existing eager fallback
reference functions such as INDEX/OFFSET remain outside this selected-read path.
ROWS/COLUMNS also still materialize reference values; unlike ROW/ISREF, they can
report a cycle when their selected singleton points back to the formula itself
(`A1=ROWS(@A1:A3)` should yield 1 in Excel and still yields `#CYCLE!`).
LAMBDA computational arguments also keep their existing eager error propagation:
Excel can return 7 for `LAMBDA(x,7)(1/0)`, while msheet propagates the error.
This slice defers reference values, not arbitrary computations.

Excel-edited resaves have **partial** context-sensitive support. Ordinary and
expanded shared cell formulas use a verified finite context table to restore
explicit `@`; CSE/dynamic-array metadata, including singleton arrays, preserves
array evaluation. The retained D2/G2 bare-reference failures now return 22 without
spilling, and scalar-function arguments versus SUM ranges retain their distinct
meaning. Actual Excel editing/saving, production reimport, subsequent precedent
edits and native/XLSX reopening are covered separately from untouched resaves.
The same saved `SUM(A1:A3*2)` expression computes 216 as a singleton dynamic array
and 128 as an ordinary legacy formula when A1:A3=11;64;33.

Unknown calls, value arrays in scalar slots, IF value-array branches,
names/structured references and unverified INDEX forms remain unchanged with
a bounded warning; this does not fix those routes. Mixed value-array/selected-reference arithmetic
also remains unverified by the import classifier: Excel's legacy
`SUM({1;2;3}*A1:A3)` = 132 for 11;22;33. Table generation templates are not translated; repaired current cells do not establish
correct filling/expansion, and affected columns receive an explicit warning.
Cached results never select evaluation meaning. Existing difference diagnostics
remain independent and cannot establish compatibility. See the adapter README
and import-fixtures provenance for the exact bounded context table.

Existing lifting limits also apply: msheet has no 1×1, single-row or
single-column value-array broadcasting in any lifting. `IF({TRUE},A1:A5)`
returns `#VALUE!` (Excel broadcasts the 1×1 condition), and `{1}+{1;2;3}`
also returns `#VALUE!`. `@IF({TRUE},A1:A3,0)` inherits `#VALUE!` rather than
selecting 11 for 11;22;33; a same-sized array condition works. Singleton
references used as operator operands are scalars; singleton value arrays
remain arrays. Full row/column and whitespace-intersection syntax remain
unsupported. Other spreadsheet applications and legacy Excel versions are **unverified**. Compiled `@` execution uses the
existing interpreter fallback; themes and performance work remain separate.

### Deliberate exclusions (not debt)

- Legacy byte/DBCS text variants (`LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`,
  `SEARCHB`, `REPLACEB`, `ASC`, `DBCS`, `PHONETIC`); Excel code-page fidelity for
  `CHAR`/`CODE` (JS/Unicode behavior is accepted).
- Formulas that depend on rendering/layout (font metrics, row heights, viewport).
- Cube/add-in functions and Google operator pseudo-functions.
- `CHOOSE` with array-valued `index_num` (broadcast form).
- Where Excel and Google Sheets differ, follow Excel.
- Locale-sensitive parsing/formatting may infer from browser `Intl`, as long as
  users can override date order etc.

### Known semantic divergences

Each item below was re-checked on 2026-10-09 by evaluating it against the full
preset (not just checking registry presence). Items the April report listed that
no longer reproduce were dropped: `POWER` overflow (now `#NUM!`), `TIME` upper
bound (>= 32768 gives `#NUM!`), `SERIESSUM` array/range coefficients,
`XLOOKUP(,...)` parsing, R1C1 `INDIRECT`, `AGGREGATE` function numbers and
hidden/filtered rows. Claims that could not be confirmed either way (`ISEVEN`/
`ISODD` coercions, `ARABIC` strictness, `IF`/`IFERROR` eager evaluation, mixed-
type approximate-lookup ordering) were also dropped — re-audit against Excel
before listing them again.

- **Observed msheet behavior; expected Excel result needs verification:** the
  `^` operator overflows to `#VALUE!` (`=10^1000`) while `POWER` returns `#NUM!`
  (the inconsistency between the two is confirmed; that Excel returns `#NUM!`
  for `^` is from memory). `TIME` with a negative argument returns `#VALUE!`
  (`=TIME(-1,0,0)`); Excel's documented/actual result (believed `#NUM!`) has not
  been checked. Neither behavior is asserted by a test.
- **Serials 1–60 (1900 fictitious leap day):** DAY/MONTH/YEAR use msheet's
  1899-12-30 epoch rather than Excel's fictitious 29 February 1900 adjustment.
  The grid and format-aware formula bar follow this same epoch, including serial
  0 (1899-12-30) and serial 30 (1900-01-29). Sticky date formats expose this
  gap after plain-number edits; time entered under custom `m/d/yyyy` displays
  `12/30/1899` (Excel `1/0/1900`).
  Excel `DAY(3.4)` is 3; msheet returns 2. Correction belongs to the date
  formula pack and is deferred. Legacy-import date calculation tests use
  serials ≥61 with computed date arithmetic, not Excel-observed oracle values.
- **Regional editor date-time spacing:** Mac Excel uses two spaces between date
  and time and pads the French hour; msheet's `formatTemporalInput` uses one space
  and an unpadded hour (`2/1/2024 3:00:00`).
- **Numeric validation uses CellSource provenance:** whole-number and decimal
  rules reject typed temporal sources even after General formatting; Excel
  validates by value. Filled numeric seeds retain number provenance under date formats.
- **Pivot date grouping after numeric reformatting:** refreshing a date-grouped
  field after Format General or a numeric column format reports “not a date or
  date-time field” per pivot; Excel behaviour is unprobed.
- **List validation compares text rather than numeric date meaning:** typed writes
  compare source input, even when the formula bar derives different text from
  the format (typed `1/2/2024`, then General, satisfies list `["1/2/2024"]` while
  its formula bar shows `45293`). Source-less values compare format-aware editor
  text: Values paste of that date satisfies the list in a date-formatted cell,
  but is rejected in General, where its editor text is `45293`.
- **Text to Columns uses source input for typed literals:** a typed date changed to
  General splits `1/2/2024` while its formula bar shows `45293`. Source-less numeric
  literals split the format-aware formula-bar text instead.
- **Unchanged F2+Enter preserves the number format:** msheet policy; Excel is unverified and needs a keystroke probe.
- **Typed date/time entry formats (not exhaustive):** month-name formats use English names in all
  locales (`2-Jan-2024` displays `2-Jan-24` in fr-FR; Excel `2-janv.-24`).
  Formula results do not infer date formats (`=DATE(...)` on General stays numeric;
  Excel applies `m/d/yy`). Excel also auto-formats `$5` as currency (probed),
  and likely `1,000` and `1E5` (unprobed); msheet does not infer those formats.
- `CODE` returns UTF-16 code units (`CODE("€")` is 8364, not Windows-1252's 128).
- `REGEX*` functions run on a JavaScript `RegExp` (text pack), not PCRE2.
- Broadcast lifting is deliberately not applied to array/reference-returning
  helpers (`TEXTSPLIT`, `XLOOKUP`, `OFFSET`, `INDEX`, `SEQUENCE`, `TAKE`, `DROP`,
  `SORT`, `SORTBY`, `UNIQUE`, `EXPAND`, `TOCOL`, `TOROW`, ...); e.g.
  `=TAKE({1,2,3},1,{1,2})` is `#VALUE!`. Scalar helpers like `LEN` do lift over
  arrays. Pending a nested-array/variable-shape composition policy.
- `VALUE`/`DATEVALUE`/`TIMEVALUE` depend on locale policy rather than literal Excel
  parity.

#### Regional short-date cell display

Built-ins 14/22 use msheet's shared Intl short-date formatter, not the OS region's
exact Excel pattern: fr-FR displays `02/01/2024`, while Excel can use `d/m/yyyy`.
The `browser` and explicit `dmy` preferences also differ in padding
(`02/01/2024` versus `2/1/2024`). Built-in 22 always appends unpadded 24-hour
`h:mm`; Excel can use the region's `hh:mm` pattern instead. Pivot member read
models update date-order spelling but retain their captured locale until the
pivot source is refreshed; changing workbook locale alone does not update it.

#### Text coercion and locale follow-ups

- **L0b:** IF/NOT conditions still accept arbitrary text; Excel accepts only
  TRUE/FALSE text (and ignores text in ranges for AND/OR). Other logical text
  coercion paths also remain for L0b. L0a leaves logical coercion unchanged.
- **Temporal follow-ups after L2b2:** localized month names remain unsupported
  (`31 déc. 2022`). Formula acceptance of the locale's own dot separator in
  de-DE, two-part ymd-as-mdy dates and en-US m/d mirrors are inferred, unprobed.
  en-US `Feb-2` (Mon-n as day when valid) remains unprobed; no parity assertion
  covers it. `Feb 30 14:30`-style month-name edges remain unprobed. Cell input
  deliberately keeps its existing grammar: `1/2`, `2/2022`, `25:00`, and
  `Feb-2` stay text today; partial dates and durations in cell input need a
  later slice. Formula decimal-dot fractional seconds are inferred, unprobed.
  Formula temporal parsing has no length cap and scans date-time separators
  in linear time. `0:00:60,9` and `1:30,5 PM` are rule-derived, unprobed.
- **TODAY/NOW on native open:** msheet replays each formula's saved evaluation
  clock, including its capture-time offset, until the next edit captures a new
  clock. Excel refreshes TODAY/NOW on open. Whether msheet should refresh on
  open is an owner question for a later slice. Partial dates replay the saved
  local calendar across time zones.
- **Currency evidence:** values and the cell side of equality criteria accept
  the resolved workbook symbol plus `€`; criterion strings accept only the
  workbook symbol (loc23 MAD). Symbols match case-sensitively and workbook
  symbols containing digits or separators cannot be stripped. `€` and `5$` in
  en-US remain inferred/unprobed. Locales outside FR/US resolve to `$` through
  the existing core currency resolver.
- **Serial 0 in date parts:** YEAR/MONTH/DAY of serials in [0,1) give
  1899/12/30 in msheet; Excel gives 1900/1/0 (loc24 `YEAR(0)` = 1900,
  `MONTH(0)` = 1, `DAY(0)` = 0). L2b1 makes this reachable from time-only and
  percent text (`YEAR("14:30")`, `YEAR("50%")`; Excel 1900). Time-only text in
  DAYS/DATEDIF now converts like Excel (loc24 `DAYS("14:30","1")` = -1).
  NETWORKDAYS.INTL with a text holiday array constant matches Excel (loc24 21).
- **L2b context/validation:** EvalContext still carries both `numeric` and
  `conversion.numeric`; derive one from the other in the follow-up. Thousands
  separator validation still accepts `%`, `(`, `)`, `/` and `:`.
- **L3/L4:** TEXT reads format strings with the resolved workbook separators and
  writes with those separators. The Format Cells custom-format box and persisted
  cell formats remain canonical. Import settings remain deferred (L4).
  TEXT General uses Excel's 11-character form; explicit cell General matches
  unformatted msheet cells (15 digits). Excel's column-width-dependent cell
  General is unsupported. Space grouping (U+0020/U+00A0/U+202F, only between
  placeholders, never trailing scaling) is inferred and unprobed (no France
  region). General mixed with digit placeholders and a foreign decimal after
  seconds are rejected by TEXT; invalid compiled cell formats fall back to
  unformatted display. Broader invalid-format validation, including unquoted
  `Standard`, remains unsupported.
  FIXED/DOLLAR use workbook separators and currency. DOLLAR always prefixes the
  currency symbol and puts negatives in parentheses; Excel follows the OS currency
  format (position and negative style). A France region would give `2 360,87 €`
  (unprobed). Automatic numeric separators and default currency symbols are fixed
  for Settings locales en-US/fr-FR; other locales still depend on host Intl/ICU.
  Localized month names remain unsupported. ARRAYTOTEXT now uses the loc18
  concise and strict separators in both dimensions; no 2-D separator gap remains.
- **Fraction renderer (Excel loc39, decimal `,`, grouping `.`):** escaped or
  quoted spaces as the whole/fraction separator remain unsupported:
  `TEXT(1234.5,"#\ ?/?")` (or `TEXT(1234.5,"#"" ""?/?")`) should return
  `1234 1/2`; msheet returns `1234,5`. Digit denominators in `0 0/0` also
  remain unsupported: `TEXT(1234.5,"0 0/0")` should return `1234 1/2`,
  but returns `1234,5`. Without a whole-part pattern, integers should retain
  their fraction: `TEXT(2,"?/?")` should return `2/1`; msheet returns `2`.
- Shared statistics collectors skip referenced text (loc19 MEDIAN/STDEV).
  Array-constant and computed-array text in `collectNumbers` is still converted,
  rather than skipped, as before L2a; conversion is now locale-aware. Excel
  parity for this distinction remains open (loc23 `SUM({"€5"}) = 0`, while
  msheet converts it). Full-date holiday-array text now follows shared implicit
  conversion too, matching Excel for NETWORKDAYS.INTL (loc24 = 21).
  Additional statistics `collectNumbers` probes (DEVSQ/GEOMEAN/HARMEAN,
  percentile and regression consumers), SERIESSUM coefficients and scalar
  matrix-algebra inputs remain unprobed. GCD retains its existing reference-text
  traversal pending a clean probe; other integer collectors skip referenced text.
- Database functions deliberately retain their own criteria engine, outside the
  shared formula value parser: numeric criteria do not match text
  cells, and numeric result collectors ignore numeric text; criteria operands
  use dot-decimal parsing. With a `v` header and values text `2.5`, text `2,5`,
  number 2.5 and text `a`, `DSUM(A1:A5,1,{"v";"<>"})` returns 2.5 and
  `DCOUNT(A1:A5,1,{"v";"<3"})` returns 1. Locale parity remains unverified.
- CF **cell value** rules and DV **number** rules use separate numeric
  comparators that ignore text. The evaluator's number < text < boolean ordering
  applies to CF expressions and DV custom formulas; extending the other rules
  is outside L0a.
- A number/decimal DV rule whose bound is a formula returning `""` now has no
  numeric operand and rejects every nonblank entry (blank acceptance still follows
  `allowBlank`). This follows loc19's `""*1 = #VALUE!`; Excel's DV behavior for
  such a bound is unprobed.

Testing note: function behavior tests live in the owning
`packages/formula-pack-*/src/__tests__` package (see the pack's own tests).

## Conditional formatting

Covered: value comparisons, text, blanks, errors, duplicate/unique, top/bottom,
above/below average, formula rules, color scales, data bars; priority, overlap,
localization, copy/paste, and structural-edit rewriting of formulas and ranges.

Icon sets are implemented (evaluator, renderer, tests).

Still missing (verified: `CONDITIONAL_FORMAT_KEYS` has no border key; the average
operators are only above/below/at-or-above/at-or-below):

1. Border output in regular rules (needs model + overlay rendering).
2. Standard-deviation average rules (extend the existing average lane; the XLSX
   codec already knows the attribute).

Divergences from Excel to decide on: `stopIfTrue` is stored and honored for any rule type, including data
bar/color scale/icon set rules (Excel disallows it for those); alignment/wrap outputs are an
intentional extension; data-bar customization is a deliberate subset. XLSX
mapping of these is covered in `docs/xlsx-compatibility.md`.

## Logical coercion probe limits

L0b follows Excel's single-condition logical conversion for formula conditions
and logical parameters. Conditional-formatting expression rules and data-validation
custom rules still use their existing conversion for the formula's final result:
nonempty text is truthy and empty text is false. That final-result text behavior
has not been probed in Excel; IF/NOT inside those formulas use L0b conversion.
TEXTSPLIT `ignore_empty` and FILTER `include` are also unprobed and retain their
existing conversion; they are not unified with logical-parameter coercion here.
A data-validation custom formula that returns an error accepts the entry
(`data-validation-check.ts`); L0b makes this more frequent (`=IF(A1,…)` over a
cell holding `""` now errors instead of rejecting). Excel's behavior is unprobed.
DAYS360 `method` still reads text as a number: Excel accepts
`DAYS360(DATE(2022,1,31),DATE(2022,3,1),"TRUE")` = 31. Probed in Excel
16.114.1: a blank-cell LINEST `const` drops the intercept, `"TRUE"` keeps it and
`"1"` is #VALUE!; a blank BINOM.DIST `cumulative` is FALSE and `"1"` is #VALUE!.
