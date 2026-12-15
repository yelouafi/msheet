# Clipboard interoperability evidence

Earlier failed native/WebKit attempts remain diagnostic history; later passes
below supersede their verification status.

Copy emits an authenticated in-process capture marker, a versioned native range
document (`application/x-msheet-ranges+json`) and plain TSV. The native
document is bound to its companion text. Changed text invalidates it, so stale
rich data cannot override the text the destination actually received. An
unsupported or stale native envelope falls back to text. The earlier
`application/x-msheet` wire format was removed before release (2026-10).

| Path | Current evidence |
| --- | --- |
| Replacement to independent replacement page | Actual macOS clipboard transfer through native copy/paste preserves translated formulas, bold formatting and border contributions. |
| Document round trip | Producer/consumer tests cover formulas, styles, borders, notes, hyperlinks, formula-based conditional formatting and validation, column widths, whole-axis outline groups and authored hiding, selected blanks, disjoint gaps and detached cuts. |
| Context-menu paste | The actual WebKit async clipboard path exposed only text in the reproduced case, changing a formula to its calculated value. Native paste is now preferred and the rich system-clipboard regression passes. Async fallback, refusal and stale-destination cases have DOM tests. |
| Replacement to ordinary textarea | Actual native paste receives the expected TSV, including calculated formula values. |
| External plain text to replacement | Verified through the real system clipboard in isolated visible Chrome, including the compiled app, calculated formula value, autosave, exact undo/redo and reload. `.tmp/current-system-clipboard-external.log` records 12 passing assertions and verified clipboard restoration. The earlier WebKit timeout remains a failed diagnostic attempt. |

Captured errors and Paste Special values retain their types; formula-looking
text literals stay text. Paste Special Values converts formulas, spill children,
and every numeric/temporal literal source through the same exact typed literal
helper as packed filtered and generated Pivot copies. Only text/boolean literal
sources retain authored content. It never reparses source display text or applies
the source number format: typed dates and percentages pasted into General become
serials and decimal values, including in XLSX export. Ordinary paste is unchanged.
Single whole-axis captures also retain their intent through portable Paste
Special: Formats transfers axis formats, dimensions, hiding and rebuilt outlines
while retaining destination content; Values/Formula clear content in the whole
destination lanes. Exact lane-count multiples tile, and non-multiples paste once.
Column-width paste from columns/sheet captures carries authored hiding without
outlines. Transpose, skip blanks, arithmetic operations, packed captures,
validation and format painter retain finite behavior; rows-capture column widths
remains width-only. Formats continues to preserve destination merges.

Source-less numeric editor text follows the destination's authored format:
regional date/time input (whole seconds), or full-precision localized percent text
when the selected numeric section's parsed scale is exactly 100. Percent products
are rounded to 15 significant digits (`0.07` → `7%`); repeated/scaled percent and
scientific formats fall back to canonical numbers. Negative dates and serials
rounding to 2958466 or above also fall back. Otherwise numeric editor text uses
15 significant digits; the captured double stays exact until edited. Whole-second
dates and times round trip; times of a day or more edit as date-time. Sub-second
times round to seconds, as in Excel; percent parsing may drift one ulp (the tested
`0.12345`, `0.5`, `0.07` cases round trip exactly). `@` presents the canonical number;
recommitting makes text. Text that would otherwise parse as a number or formula is
escaped in the editor for recommitting. Serials 0–60 use msheet's epoch in the
formula bar as in the grid; see [known gaps](known-gaps.md).

Run the real rich-clipboard test with `npm run test:webview:clipboard`. It uses
Bun.WebView with separate ephemeral pages and a temporary compiled AppKit helper.
The helper saves every original clipboard flavor, verifies restoration, and
avoids overwriting a newer unrelated clipboard. It prints no original clipboard
data. Browser operations and helper processes have bounded waits, and a failed
restoration retains the recovery file rather than deleting it.

With the Mac unlocked, `MSHEET_SYSTEM_CLIPBOARD_EXTERNAL=1 npm run test:webview:clipboard`
also runs the external-text case, which defaults to isolated visible Chrome.
The rich path defaults to WebKit. The compiled-app rich pass is recorded in
`.tmp/current-system-clipboard-rich-same-origin.log` (7 assertions); prior host
exits remain failed attempts. These results establish the tested macOS/WebKit
and macOS/Chrome paths, without claiming Firefox or other-platform coverage.
