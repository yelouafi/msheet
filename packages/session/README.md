# Session selection intent

`session.select()` accepts caller-supplied `whole: "rows" | "columns" | "sheet"`.
Session pins flagged ranges to the current worksheet extent before publishing
them. An unflagged A1 range remains finite even when it spans the current grid,
except at Excel's maximum worksheet extent.

Coalescing a whole-sheet area with a whole-column area yields `"columns"`, the
common intent. Finite contributors clear intent, and partial pieces produced by
coalescing lose flags that would incorrectly widen them when pinned.

Runtime command and read ranges omit the session-only `whole` field. Operations
on axis defaults encode intent using runtime whole-axis coordinates instead.

Header clicks and keyboard whole-area gestures share merge expansion and range
orientation. Ctrl+Space selects every area's columns; Shift+Space selects every
area's rows, preserving area order, duplicates and the active cell. Applying the
opposite axis to a whole area selects the sheet. Neither gesture changes history
or recent Go To targets, scrolls, or acts during editing.

Shift+Arrow keeps the last area's whole intent and retains earlier areas. Whole
columns extend/shrink horizontally, whole rows vertically, skipping hidden,
collapsed and filtered indices (filters apply only to rows). Orthogonal arrows,
whole-sheet arrows and grid-edge extends publish nothing; the grid never grows.
The active cell stays fixed and the unexpanded focus allows shrinking across
merges. Shift+click on a cell produces a finite block. Ctrl+Shift+Arrow is outside
this slice; a future jump-extend must reuse the whole-extend rule.

Ctrl/Cmd+A selects the active cell's merged current region, then the sheet when
the single selected area's bounds equal that region (ignoring whole intent), or
immediately for an isolated cell. Further presses retain a whole-sheet selection.
It preserves the active cell, history and Go To
recents, with no scroll. Shift+Arrow extends from the region corner opposite the
active cell on each axis; an interior active cell extends the end edges.
A calculation limit leaves selection unchanged; editing
leaves the keys to the editor. Dialog reference picks project the live selection,
as with header clicks. Excel's three-press table progression is a divergence:
we use region → sheet. Protected-sheet locked-cell selection rules are not
enforced, consistent with header clicks.

## Reference picking

Whole areas label as axis references in formula mode: `C:E`, `3:5`, or
`1:1048576` for the whole sheet, without name or structured-reference substitution.
Defined-name defaults use qualified whole-axis formulas. Range-mode
fields opt into whole labels with `axes: "whole"` (CF Applies to and DV list source); other fields
keep finite picks. The flag is rejected in formula mode.
`WorkbookReferencePickProjection.ranges` stays grid-clipped; `whole` marks areas
projected as whole labels. Each area is formatted independently and joined
with the existing formula dialect list separator.

Dialog picks (`beginReferencePick`) mirror the live selection, including Excel's
merge expansion of header selections: merging B5:B6 then picking row header 5
produces `5:6`; merging C2:D2 then picking column header C produces `C:D`.
Cell-editor formula header picks do not merge-expand (row header 5 stays `5:5`).

The existing maximum-extent selection rule also applies to dialog picks:
dragging C1:C1048576 on a 1,048,576-row grid selects a whole column and projects
the equivalent `C:C`. The same cell-editor drag stays finite as `C1:C1048576`.

## Whole-reference inputs

| Field | Whole rows / columns / sheet |
| --- | --- |
| Formula fields | Store axis formula text losslessly. |
| Defined names without `=` or with all-absolute whole addresses | Store qualified absolute axes, e.g. `='Sheet1'!$C:$C`; Name Manager defaults use this form. |
| Defined names with explicit `=` and relative whole addresses | Retain relative formula semantics with a qualified target, e.g. `=C:C` stores `='Sheet1'!C:C`. |
| Go To and Name Box | Select the grid-clipped area with `whole`, including static formula-backed names. History retains a name's label. |
| Create Table / Resize Table | Reject `wholeAxisUnsupported`. |
| Pivot source / destination (insertion and editing) | Reject `wholeAxisUnsupported`. |
| Chart range-text source / series / category / name-cell references | Reject `wholeAxisUnsupported`, including named and multi-area inputs. |
| Hyperlink range authoring | Reject `wholeAxisUnsupported`; range annotations store coordinates. |
| Formula hyperlinks and named hyperlink targets | Retain formula text or name identity; following whole targets is supported. |
| CF Applies to / DV target ranges | Accept whole rows, columns and sheet in worksheet space, including finite ranges beyond the grid. |
| DV list source | Accept and pick whole rows, columns and sheet in worksheet space. |

Finite range fields reject whole references until their models can store them.
Reference resolution recognizes Excel's full extents before clipping: `C:C`
becomes whole columns, `$3:$5` whole rows, and `1:1048576` or `A:XFD` the whole
sheet. Partial out-of-grid rectangles remain invalid.

Defined-name input without `=` or with an all-absolute whole address stores a
qualified absolute axis formula: `$C:$C`, `=$C:$C`, `C:C`, and
`$C$1:$C$1048576` become `='Sheet1'!$C:$C`; `$5:$5` becomes
`='Sheet1'!$5:$5`; the full sheet becomes `='Sheet1'!$1:$1048576`.
The typed sheet prefix wins, otherwise the active sheet supplies the prefix.
Explicit `=C:C` stays relative and stores `='Sheet1'!C:C`: it evaluates relative
to the retained authoring cell and is unavailable for static navigation.
Routing does not depend on the current grid: `AE:AE` and `=AE:AE` on a 30-column
grid store `='Sheet1'!$AE:$AE` and `='Sheet1'!AE:AE`, respectively. Go To remains
`invalidReference` when the target column is outside that grid. Updating a formula
name retains its original authoring sheet and base cell; the new reference's
unqualified target still uses the active sheet.

Existing identity-backed chart sources retain the name rather than coordinates.
Whole names in the chart source catalog have no selection command and report
`wholeAxisUnsupported`. Existing source readers resolve formula-backed names and
expose bounds/calculation errors
through the chart editor's data-unavailable message. DV named list sources also
resolve formula definitions; a whole list outside the grid reports `invalidRange`
instead of reading the name's placeholder coordinates.

## Regional cell date formats

The Date menu applies `m/d/yy` (Excel built-in 14), with a regional preview.
Cell display interprets exactly `m/d/yy` and `m/d/yy h:mm` (built-in 22),
case-insensitively, using the shared core temporal date formatter and workbook
locale/date-order preference. Both parts of 22 use the same serial rounded to
one second; the time is 24-hour unpadded `h:mm`, without seconds. Calls without
a locale use the host Intl locale, as the existing temporal display path does.
Literal custom formats such as `m/d/yyyy` remain literal and label Custom;
locale-baked `d/m/yyyy` is no longer the Date preset. Time and Date time menu
presets are unchanged. Formula `TEXT` format strings remain literal, including
`TEXT(45293,"m/d/yy")` → `1/2/24`. F2 derives temporal input spelling separately:
fr-FR grid `02/01/2024` becomes editor `2/1/2024`.

## History-transparent commits

Row-height refresh and `sheet.setZoom` advance workbook revisions while keeping
both undo and redo depths unchanged. The timeline composes their transitions
into adjacent history boundaries. Session restoration carries runtime-declared
history-exempt sheet fields (`zoom`) and refreshes row heights before publishing;
zoom therefore survives undo/redo even without a row-height resolver.

A history-transparent producer must not change anything a revision-pinned draft depends on.

These presentation commits retain selection, clipboard marquees, feedback and
open cell edits. Revision-pinned panel commands (including named ranges and
charts) and queued intents may rebase across an uninterrupted sequence of such
commits; ordinary edits and restoration end that sequence and retain stale guards.
The shared panel command queue lives in session so validated draft revisions
remain valid through later commands queued by the same panel. Its contiguous
revision interval includes every transparent publication, but an external edit
breaks the interval even when a pending background command later succeeds.
A measured undo interrupted only by a transparent publication retries the
recomposed history head within the same request.
The toolbar sheet-view read model exposes active-sheet zoom destinations for
steps, reset and arbitrary slider values; hosts dispatch those descriptors.

### Rich cell text display

`display.runs` contains text and validated run overrides, with run colours resolved
against the captured workbook theme. Run-set attributes win over all cell sources
(including conditional formatting, table/pivot bold and colour, hyperlinks and
number-format colours); absent attributes inherit the final plain-cell style.
This Excel precedence rule is owner-specified; probe X6 remains unprobed.
Session chooses segments from the formatter's explicit sole-`@` offset, never a
substring heuristic. Renderer owns the single merge and all geometry. Editing and
other grid text substitutions structurally drop runs; the editor uses plain input.
