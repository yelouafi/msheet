# Renderer

## Canvas overflow and gridlines

Canvas hides vertical grid segments strictly inside the union of painted overflow
line spans in that row. Text painting and suppression share font measurement,
alignment (including the blocked-right fallback), indent, icon slot and clip
geometry. The background pass computes suppression from all cells in the pane,
including cached owners, before drawing gridlines. Horizontal gridlines, fills,
explicit border overlays and merged cells retain their existing behavior.

Suppression is local to each pane, just like text: a frozen heading can hide
boundaries within its frozen pane, but cannot hide boundaries in the scrolled
pane; left overflow from a scrolled owner cannot hide frozen-pane gridlines.
An off-screen owner inside the window overscan still paints and suppresses;
an owner beyond the existing 240px horizontal overscan paints no text and adds
no suppression. Centre-across runs expand this owner search as described below; ordinary overflow keeps this bound.

Known cache gaps for ordinary overflow, outside B0: incremental scrolling can retain an owner's text
after the owner leaves the window; its suppressed gridlines now remain with that
cached text until a full repaint. Leading outer sheet edges can also differ
between incremental and full paints: restoring a cleared first row/column adds
its top/left grid segment, while the full pass only draws bottom/right segments.
The pixel comparisons for B0 exercise interior scroll positions.

## Centre across selection

Canvas resolves runs in sheet space through `center-across-selection.ts`, whose
input is the effective session alignment/content/merge facts and column geometry
(the same contract is available to print). A content cell owns itself and the
following empty centre-across cells up to a non-centre-across cell, content
(including `=""`) or a merge. Hidden zero-width columns are skipped whatever they
contain. Fills do not affect runs. Resolution is memoized per row/frame and shared
by panes, with bounded searches outside the window; panes include off-window run
owners whose runs intersect their window, even beyond the ordinary overflow
overscan. Cell rectangles still own fills and controls; separate text rectangles
centre and wrap within the run. Clip-style, merged, data-bar and icon-set owners
retain plain centre in their own cell.

Vertical grid segments strictly inside the whole run span are hidden when its
owner has non-empty displayed text and is not being edited, even where glyphs do
not reach or all lines are vertically clipped. Visible overflow beyond the run
adds its painted spans through the same B0 helper. Wrapped owners lay out within
the run width (Excel-backed: `b1b-big.png`, row 3); text wider than the run wraps
within that width (unprobed). Editing or an empty-formula owner restores run
gridlines. Clearing a follower's background redraws the intersecting run text;
entering/leaving run owners invalidate retained foreground pixels.

Accepted divergences from Excel:
- Empty followers of an owned run block other cells' overflow. Excel permits
  overlapping text in the row-12 probe; msheet keeps the runs from overlapping.
- A run is capped at 256 physical columns from its owner, including hidden
  columns, independently of the window or pane. Remaining empty cells are
  unowned. This bounds work for whole-row centre-across formats.

Frozen-pane rule (unprobed in Excel): runs remain sheet-level, but text and run
grid suppression are painted only in the owner's pane and clipped at the freeze
line. Follower blocking is independent of the pane. The editor and print retain
B1a's plain-centre fallback; print runs are deferred to B1c2.

## Print

Print preview and browser printing use the same mm DOM. The renderer owns text
placement and per-page gridline segments; vertical boundaries strictly inside
painted overflow spans are hidden per row, while the frame, horizontal lines,
fills and explicit borders remain unchanged. Print runs remain deferred to B1c2.

The required host measurement port returns CSS pixels for the exact printed font
(family, scaled point size, weight and style). The browser adapter and DOM use the
same renderer font string; 96 CSS px/in converts to mm without another scale
factor. Default print text now uses the grid font. Canvas measurement versus DOM
shaping can differ by sub-pixel rounding. Too-wide right-aligned text blocked on
the left prints its start, matching canvas's left-alignment fallback.

Pre-existing limitations: print ignores indentLevel and does not pass hasCheckbox
to blocksTextOverflow. Canvas excludes vertically clipped lines from its span
union, whereas print may include all explicit lines.
