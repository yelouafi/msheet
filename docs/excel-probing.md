# Probing real Excel

When the expected behavior is Excel's and nobody is sure what Excel does, ask
Excel instead of guessing. Rule: match Excel unless the behavior is plainly
legacy-compatibility baggage; escalate such divergences to the owner.

## Tool

`node scripts/excel-probe.mjs cases.json [--json]` drives the installed Excel for
Mac through the AppleScript object model. Each case runs a list of steps
(`set` formulas/values via `formula2`, `clear` contents, `rebuild`) in a fresh
unsaved workbook and reads the listed cells after every step, so it shows
Excel's incremental result and, after a `rebuild` step, its full-recalc result.
The case format is documented at the top of the script. Normally keep case files
in the scratchpad; the durable record is the msheet test that encodes the result,
with a comment naming the Excel version and date. The owner-requested LET handoff
cases below are retained so a local Codex session can run them.

## LET handoff cases

Run the capability controls first on the Mac with Excel:

```sh
mkdir -p .tmp/let
node scripts/excel-probe.mjs docs/fixtures/excel-probes/let-capability.json --json > .tmp/let/capability-results.json
```

`classic-control` must calculate `6`, and at least one LET control must calculate
`6`. A `#NAME?` result for both LET controls means this entry path cannot answer
the LET questions. The installed version's object-model limitation is recorded
below; do not treat a batch of unsupported-function errors as semantic evidence.
A local session may need a LET-capable Excel version or another verified entry
path. UI entry still requires the Accessibility permission described below.

Once the unprefixed LET control works, run the semantic cases sequentially:

```sh
node scripts/excel-probe.mjs docs/fixtures/excel-probes/let.json --json > .tmp/let/results.json
```

If only the prefixed control works, the local session should use that verified
entry path on a scratch copy of the semantic inputs and record the change.
These cases collect observations; they contain no guessed expected results.
Each formula runs in its own unsaved workbook, so an invalid name or argument
count rejected at entry does not prevent the other cases from running. The
runner records that rejection as a case error, distinct from an evaluated cell
error. Array cases read every spill cell, and the reference case edits its source
before rebuilding.

The cases cover sequential and nested lexical scopes, case-insensitive lookup,
shadowing, duplicate and invalid names, omitted arguments, the 126-binding
boundary, unused errors and dependency chains, error precedence, references,
arrays and repeated volatile-value use. RAND/NOW cases also record observations
after an unrelated edit and full rebuild. A constant result with an unused RAND
cannot prove that the expression was skipped or that the formula is nonvolatile;
NOW equality alone cannot establish an evaluation count. Preserve those limits
when turning observations into implementation requirements.

Return the capability and semantic JSON outputs with any entry-path changes or
rejections that need explanation. The runner includes the Excel version, date,
and per-step formulas and displayed values. Results remain scratch artifacts;
confirmed behavior belongs in focused msheet regression tests. On Linux this
runner requires a Mac handoff: `osascript` is unavailable.

## Safety

- The runner never saves; each probe workbook is closed with `saving no`, also
  on errors. Serialization probes may save only their own scratch workbook
  under `.tmp/`, never an owner workbook.
- Workbooks already open belong to the owner. The tool compares the open
  workbook list before and after and warns on any difference. Close only a
  workbook the probe created, after checking it is empty, and never issue a
  blanket close.
- Excel runs one probe at a time; do not run probes in parallel.

## Entry-path limits (Excel 16.114, 2026-10-19)

After Microsoft 365 activation, restart Excel before rerunning capability
controls. LET returned `#NAME?` until restart, then both LET controls returned
`6`. Historical unsupported-function results from the unactivated installation
are not current capability evidence.

The AppleScript `formula2` setter silently rejects some entries: the cell stays
blank with no retained formula, without a case exception. This includes a long
classic `LEN` control as well as long LET inputs; do not infer LET name/argument
limits from those blank results. It also accepted reference-shaped labels that
real UI entry rejected (`A1`), so verify suspicious naming results through UI.
UI entry on this Mac uses semicolons for argument separators.

UI controls confirmed: `A1` rejected; `c`, `R1C1` accepted in A1 mode;
126 bindings accepted; 249-character labels accepted, 250 rejected. The saved
scratch XLSX spells the baseline `_xlfn.LET(_xlpm.x,2,_xlpm.x*3)` and a nested
lambda `_xlfn.LAMBDA(_xlpm.y,_xlpm.x+_xlpm.y)(3)`.
Headless LET tests cite these observations. Invalid entries are represented by
`#VALUE!` in msheet rather than an Excel entry dialog. RAND/NOW repeated-value
probes do not establish exact execution counts or unused-binding volatility;
context/resource tests separately protect msheet's once-on-use binding contract.

Follow-up `formula2` probes confirmed reference-valued bindings preserve `ROW`,
`ISREF` and `OFFSET` behavior, and a returned blank reference displays zero.
Local LAMBDA bindings and aliases are callable and capture preceding bindings;
a nearer scalar LAMBDA parameter masks an outer callable, including through
an alias (`LET(f,LAMBDA(x,x+1),LAMBDA(f,LET(g,f,g(3)))(2))` → `#VALUE!`).
Saved Excel XML prefixes local callees (`_xlpm.f(3)`); built-in calls such as
`SUM(3)` retain precedence and remain unprefixed.

Step kinds: `set`, `clear`, `move` (native cut + paste), `copy`, `bold`,
`numberFormat` (invariant format code per cell), `clearFormats`, `rebuild`.
Displayed values follow this Mac's French locale (decimal comma, `.` grouping),
so convert separators before comparing with en-US oracles. Structural edits (insert/delete rows) and sorts are
not in the tool yet; add a step kind when a probe needs one.

## HYPERLINK observations (Excel 16.114, 2026-10-19)

Isolated `formula2` probes confirmed: an absent friendly-name argument returns
the target value; an explicit empty argument slot or blank cell returns numeric
zero; `""` stays empty; numeric and Boolean labels keep their types. Target
errors precede label errors. `SUM(HYPERLINK(url,"12"))` returns `12`, whereas
`SUM({"12"})` returns zero: presentation must not turn scalar labels into arrays.
Cell-supplied targets and IF/LET composition preserve ordinary dependencies.

UI Open Hyperlink checks against a controlled local HTTP server reached the
expected direct, IF and LET destinations. Concatenation also transforms the
address (`HYPERLINK(url,label)&"!"` reached `url!`); LEN of the link produced an
invalid address. Formula links are absent from Excel's range `hyperlinks`
collection, so collection counts alone do not prove navigation availability.
No destination was followed by a calculation probe; UI navigation used local
probe endpoints only. The probe-created workbook was closed without saving.

## Recorded results

Excel 16.113.3 (2026-10-12), typed error constants, entered through `formula2`
with `excel-probe.mjs` (`probe-a.json`, `probe-a2.json` in the review scratchpad).
The headless regression tests are `typed-error-literals.test.ts` in
`workbook-runtime` and `workbook-typed-error-literals.test.ts` in `session`.

| Typed input | Excel result |
| --- | --- |
| `#N/A`, `#n/a`, `#DIV/0!`, `#div/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#NULL!` | error values; lowercase inputs display in uppercase |
| `#GETTING_DATA` | error value (not supported by msheet) |
| ` #N/A`, `#N/A ` | text; surrounding spaces preserved |
| `'#N/A`, `#N/Ax` | text |
| `#SPILL!`, `#CALC!`, `#FIELD!`, `#CYCLE!` | text |
| `=ISERROR(#SPILL!)`, `=ISERROR(#CALC!)` | formulas not accepted |

For a typed `#N/A` in A1: `ISNA(A1)` is TRUE, `ISTEXT(A1)` FALSE,
`ERROR.TYPE(A1)` 7, `IFERROR(A1,"x")` "x", and `SUM(A1)` `#N/A`.
This slice follows the classic seven error names; French error names and
`#GETTING_DATA` are outside its scope.

Excel 16.113.3 (2026-10-10), spill collisions. Cases lived in the scratchpad
(`c1`..`c6`, `dup`); the msheet tests that cite "Excel 16.113.3 2026-10-10" are in
`packages/workbook-runtime/src/__tests__/spill-collision-priority.test.ts` and
`spill-cycle-geometry.test.ts`. A2 `={1,2}` and B1 `={10;20}` meet on B2.

| Case | Excel result |
| --- | --- |
| c1 A2 entered first / B1 first | the first entered keeps its cells; the other is `#SPILL!`; same after full rebuild |
| c1 far anchors (D5 first, then E1 over E5) | D5 keeps E5 although E1 is earlier in row-major order |
| c1 clear the winner | the loser spills; entering the cleared formula again makes it the newcomer (`#SPILL!`) |
| c1 re-enter the winner with new values / re-enter the loser | the winner keeps its claim / the loser stays `#SPILL!` |
| c3 winner shrinks, then regrows | the loser takes the freed cell; the regrown winner is `#SPILL!` |
| c3 a spill grows into a cell another showing spill holds | the grower is `#SPILL!` |
| c3 two newcomers freed together (typed value cleared) | Excel's own unsaved edit order decides; msheet uses the upper-left anchor (documented divergence) |
| c4 move the winner away / back onto the loser | the loser spills / the moved formula is a newcomer (`#SPILL!`) |
| blocked-self (`probe-blocked-cycle.json`, 2026-10-12): A2="x", A1 `=ROW(A1:A3)+COUNTA(A2:A3)` | `#SPILL!`, also after full rebuild; clearing A2 spills 1,2,3; retyping "x" restores `#SPILL!` |
| c2 formula whose spill covers a cell it reads | keeps its spill geometry, flagged circular, with order-dependent values (msheet shows `#CYCLE!` in every cell) |
| c5 bold, then clear formats on the winner | keeps its cells |
| c5 a cell the winner references is moved (formula rewritten) / a precedent value is edited | keeps its cells |
| c5 paste of an identical formula onto the winner | keeps its cells |
| c5 paste of a different formula onto the winner | newcomer: `#SPILL!`, the loser wins |
| c6 a different formula typed into the winner (`=COLUMN(C1:D1)`) | keeps its cells |
| dup duplicate the sheet (Move/Copy, create a copy) | the copy shows the same winner, also after full rebuild |

Rule these results give: a claim is released only when a placement (paste, fill,
move target) puts a different formula in the anchor.
