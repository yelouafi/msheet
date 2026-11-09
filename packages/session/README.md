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
Range-mode fields remain finite until their models support whole ranges.
`WorkbookReferencePickProjection.ranges` stays grid-clipped; `reference` is the
source of truth for whole areas. Each area is formatted independently and joined
with the existing formula dialect list separator.

Dialog picks (`beginReferencePick`) mirror the live selection, including Excel's
merge expansion of header selections: merging B5:B6 then picking row header 5
produces `5:6`; merging C2:D2 then picking column header C produces `C:D`.
Cell-editor formula header picks do not merge-expand (row header 5 stays `5:5`).

The existing maximum-extent selection rule also applies to dialog picks:
dragging C1:C1048576 on a 1,048,576-row grid selects a whole column and projects
the equivalent `C:C`. The same cell-editor drag stays finite as `C1:C1048576`.
