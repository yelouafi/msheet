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
The case format is documented at the top of the script. Keep case files in the
scratchpad; the durable record is the msheet test that encodes the result, with
a comment naming the Excel version and date.

## Safety

- Excel is a trial: it cannot save, and that is fine. The tool never saves;
  each probe workbook is closed with `saving no`, also on errors.
- Workbooks already open belong to the owner. The tool compares the open
  workbook list before and after and warns on any difference. Close only a
  workbook the probe created, after checking it is empty, and never issue a
  blanket close.
- Excel runs one probe at a time; do not run probes in parallel.

## Limits of the installed Excel (16.113.3, 2026-10-10)

- Functions newer than about Excel 2016 (`IFS`, `XLOOKUP`, `SEQUENCE`, `LET`,
  `SORT`, and the `#` spill operator) evaluate to `#NAME?` through the object
  model, with or without `_xlfn.` prefixes or `local` variants. Dynamic arrays
  themselves work: array constants (`={1,2;3,4}`) and classic array-returning
  functions (`ROW(1:3)`, `OFFSET`, `INDEX`, `TRANSPOSE`, `IF` over arrays) spill.
  Translate probe cases into those.
- Keystroke (UI) entry would need macOS Accessibility permission for the
  terminal, which is not granted; ask the owner before relying on it.
- Structural edits (insert/delete rows), moves and sorts are not in the tool
  yet; add a step kind when a probe needs one (Excel's `insert into range`,
  `delete range`, and `cut` + `paste worksheet` for native moves).
