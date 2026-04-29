# Conditional Formatting Gap Report

Generated: 2026-04-29

## Scope

- Goal: compare `msheet`'s current conditional-formatting engine and UI against mainstream Excel conditional formatting, then turn the remaining gaps into a roadmap-friendly backlog.
- Explicit non-goal: `.xlsx` serialization / import-export parity is out of scope for this report.
- Current repo evidence: [`packages/engine/src/engine/core/types.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/core/types.ts), [`packages/engine/src/engine/conditional-formatting.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/conditional-formatting.ts), [`packages/engine/src/engine/SpreadsheetSession.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/SpreadsheetSession.ts), [`packages/engine/src/engine/structural.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/structural.ts), and [`apps/msheet/src/ui/ConditionalFormatPanel.tsx`](/Users/yelouafi/cod/demos/msheet/apps/msheet/src/ui/ConditionalFormatPanel.tsx).
- Primary engine-test evidence for this slice: [`packages/engine/src/engine/__tests__/conditional-formatting.test.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/__tests__/conditional-formatting.test.ts).
- Primary Excel sources:
  - [Use conditional formatting to highlight information in Excel](https://support.microsoft.com/en-us/office/use-conditional-formatting-to-highlight-information-in-excel-fed60dfa-1d3f-4e13-9ecb-f1951ff89d7f)
  - [Use data bars, color scales, and icon sets to highlight data](https://support.microsoft.com/en-gb/office/use-data-bars-color-scales-and-icon-sets-to-highlight-data-f118d0a6-5921-4e2e-905b-fe00f3378fb9)
  - [Use a formula to apply conditional formatting in Excel for Mac](https://support.microsoft.com/en-us/office/use-a-formula-to-apply-conditional-formatting-in-excel-for-mac-34093090-235b-4476-a7ce-1da7880c750f)
- This report focuses on worksheet conditional formatting. Excel table / PivotTable-specific CF scoping is not audited here because that broader product surface does not currently exist in `msheet`.

## Legend

- `✅` implemented and close enough for the current parity target.
- `🟡` partially implemented: good core coverage, but important Excel surface is still missing or divergent.
- `❌` missing.
- `➕` deliberate or current extension beyond Excel's normal conditional-formatting surface.

## Snapshot

- `msheet` already has strong coverage of the high-value rule families: value comparisons, text, blanks, errors, duplicate/unique, ranked values, averages, formulas, color scales, and data bars.
- The rule-creation UX is now also in a better place: instead of one long rule list, the side panel uses a family-first custom dropdown flow (`Cell state`, `Visual`, `Top / bottom & average`, `Numbers`, `Text`, `Dates`, `Formula`) and then a second dropdown for the exact rule inside that family.
- The biggest remaining Excel-parity gaps are `borders`, `standard deviation` average rules, and `icon sets`.
- The biggest semantics divergence today is `Stop If True`: the engine supports it, but Excel's docs say the checkbox is unavailable for `data bar`, `color scale`, and `icon set` rules.
- The biggest product extension relative to Excel is that regular conditional-format rules can currently set `alignment`, `vertical alignment`, and `wrapping`, which Excel's documented CF formatting surface does not emphasize.
- A previously important fidelity gap is now closed: structural edits rewrite conditional-format formulas, formula operands, and formula-based color-scale/data-bar stops alongside `Applies to` ranges.

## Rule-Type Parity

| Area | Status | Notes |
| --- | --- | --- |
| Number comparisons (`>`, `>=`, `<`, `<=`, `=`, `!=`, `between`, `not between`) | ✅ | Implemented as `cellValue` rules, with literal or formula operands. |
| Text comparisons (`contains`, `not contains`, `begins with`, `ends with`, `equal to`) | ✅ | Implemented as `text` rules; operand can also be formula-driven. |
| Blank / non-blank | ✅ | Implemented as `blank` / `nonBlank`. |
| Explicit date comparisons (`is`, `before`, `on or before`, `after`, `on or after`) | ✅ | Implemented as `date` rules with explicit date operands. |
| Relative date presets | ✅ | Supports `today`, `yesterday`, `tomorrow`, `last 7 days`, `last/this/next week`, and `last/this/next month`. |
| Errors / no errors | ✅ | Implemented as dedicated error-state rules in the engine and side panel. |
| Top / bottom items and percent | ✅ | Implemented as `rankedValues` with `top|bottom` and `count|percent`. |
| Above / below average | ✅ | Mean-based variants are implemented: above, below, at-or-above, at-or-below average. |
| Standard-deviation average rules | ❌ | Excel documents one-, two-, and three-standard-deviation variants; the current model has no equivalent. |
| Duplicate / unique values | ✅ | Implemented end to end. |
| Custom formulas | ✅ | Implemented with canonical storage, localized UI round-tripping, and relative-reference translation on copy. |
| Color scales | ✅ | 2-color and 3-color scales are implemented with `min/mid/max/number/percent/percentile/formula` stops. |
| Data bars | 🟡 | Core data bars are implemented, including min/max stops, negative color, axis color, and hide-value. The richer Excel tuning surface is still narrower in `msheet`. |
| Icon sets | ❌ | Not implemented in the rule model, evaluator, or panel. |

## Formatting-Output Parity

Excel's main documentation describes conditional-format output categories as `number`, `font`, `border`, and `fill`.

| Output | Status | Notes |
| --- | --- | --- |
| Fill color | ✅ | Regular rules, color scales, and data bars all drive fill-like output. |
| Font color / bold / italic / underline / strikethrough | ✅ | Implemented in the regular-rule toolbar and evaluator merge path. |
| Font family / font size | ✅ | Implemented as part of regular-rule formatting. |
| Number / display format | ✅ | Implemented via conditional `displayFormat`. |
| Border | ❌ | Biggest remaining regular-format parity gap. Borders live outside `CellFormat` today, so this needs model + evaluator + overlay work. |
| Alignment / vertical alignment / wrapping | ➕ | Supported by `msheet`, but not part of the Excel conditional-format categories emphasized in the docs above. |

## Rule Manager and UX Parity

| Area | Status | Notes |
| --- | --- | --- |
| Side-panel rule manager | ✅ | Not the old desktop Excel modal; closer to the Excel web task-pane model. |
| Family-first rule picker | ✅ | Rule creation now uses two custom dropdowns: first choose the rule family, then choose the exact rule. This avoids the earlier giant flat picker while keeping the taxonomy visible. |
| View rules for `selection` vs `worksheet` | ✅ | Implemented in the panel and aligns with Excel's scoped rule-management concept. |
| Add / edit / delete / duplicate / reorder | ✅ | Implemented end to end. |
| Edit `Applies to` with grid selection | ✅ | Works for new and existing rules. Multi-range text is localized for the active formula dialect and stored canonically as ranges. |
| Focused-input range picking for formulas / operands | ✅ | Panel selection targeting now behaves like in-cell formula editing and uses the same range-highlight style. |
| Clear rules from selected cells / whole worksheet | ✅ | Implemented through selection clearing and sheet-wide clearing actions. |
| `Stop If True` control | 🟡 | Implemented, but currently available for rule types where Excel says the checkbox should be unavailable (`data bar`, `color scale`, `icon set`). |
| Find all cells with conditional formatting / same formatting | ❌ | Excel documents `Find & Select` / `Go To Special` helpers; `msheet` does not currently expose a CF-specific discovery tool. |

## Engine and Lifecycle Parity

| Area | Status | Notes |
| --- | --- | --- |
| Rule precedence order | ✅ | Rules are evaluated in priority order. |
| Conflict resolution | ✅ | Non-conflicting keys combine; conflicting keys are won by the higher-priority rule. |
| Conditional formatting vs manual formatting | ✅ | Conditional-format patches override base cell-format keys for the same properties. |
| `Stop If True` short-circuit | ✅ | Implemented in the evaluator, with the UI caveat noted above. |
| Canonical storage + localized editing of CF formulas | ✅ | Rule formulas and formula operands now round-trip like normal cell formulas. |
| Relative reference translation on CF copy/paste | ✅ | CF formulas and formula operands are translated when rules are copied. |
| Structural edits move `Applies to` ranges | ✅ | Insert/delete row/column operations transform stored CF ranges. |
| Structural edits rewrite CF formula bodies | ✅ | Structural row/column edits now rewrite custom CF formulas, formula operands, and formula-based visual stops, including cross-sheet references. |

## Important Divergences vs Excel

1. `Stop If True` is a little too permissive today.
   Excel's docs say the checkbox cannot be used for `data bar`, `color scale`, or `icon set` rules. `msheet` currently stores and evaluates `stopIfTrue` for any rule type.

2. Conditional-format outputs are slightly broader than Excel's documented CF format categories.
   `msheet` supports alignment-related outputs (`align`, `verticalAlign`, `wrapStyle`) in regular rules. That is useful, but it is not part of the main Excel parity target.

3. Data bars are good, but not yet a full Excel-style customization surface.
   The core feature is there. The report still treats it as partial because the current model is intentionally smaller than Excel's full set of data-bar options.

## Recommended Next Slices

1. Conditional-format borders
   - Highest regular-format parity value.
   - Requires engine-model support plus overlay rendering.

2. Standard-deviation average rules
   - Extend the existing average lane instead of inventing a separate mechanism.

3. Icon sets
   - The last big visual family after borders and the smaller rule gaps.

## Bottom Line

`msheet` is already past the "toy conditional formatting" stage. The engine and panel cover most of the everyday Excel rule families and already have solid priority, overlap, localization, copy/paste behavior, and a much more scalable rule-creation UI than the earlier flat picker.

The remaining gap is now pretty clear:

- missing rule families: standard-deviation averages, `icon sets`
- missing format output: `borders`
- smaller semantics cleanup: Excel-style `Stop If True` restrictions for visual rules

That is a good place to be, because the backlog is now mostly a sequence of clean vertical slices rather than a fuzzy rewrite.
