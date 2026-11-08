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
