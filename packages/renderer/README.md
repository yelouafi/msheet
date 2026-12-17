# Renderer

## Worksheet zoom

Frames derive zoom from the active sheet in their captured document snapshot,
including same-sheet commits. View preferences contain no zoom. Headers, cells,
editor and object overlays share that frame scale; layout caching keys include
sheet identity and zoom. The status bar uses an Excel-style piecewise linear
slider: 10–100% on the left half and 100–400% on the right. Pointer drags draft
locally and commit on release; keyboard arrows commit steps of 10%.

Viewport reconciliation preserves each pane's leading cell and fractional offset
when worksheet zoom changes. Layout caches use the complete workbook snapshot;
semantic consumers may use its `contentIdentity`, which the runtime retains only
when a history-transparent commit changes exclusively history-exempt sheet fields.

## Selection tint

The frame decorates every selected cell with `#e8f0fe`, except the active cell
and a merge containing it. Cached document cell panes carry no selection tint.
Canvas multiplies the tint after text and data bars, over every fill source;
white and unfilled interiors both become `#e8f0fe`, and yellow `#ffff00` becomes
`#e8f000`. Dark fills use the same multiply rule with no adaptive contrast;
the selection outline carries the selection. This is a known divergence pending
an Excel check.

## Canvas overflow and gridlines

Canvas hides vertical grid segments strictly inside the union of painted overflow
line spans in that row. Text painting and suppression share font measurement,
alignment (including the numeric-only blocked-left fallback), indent, icon slot and clip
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
Automatic row height and row auto-fit wrap a centre-across owner at its run width
(Excel: B1 probe Q3, 2026-11-06; artifact not retained); text wider than the run
wraps within it (unprobed).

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
line. Follower blocking is independent of the pane. The editor retains B1a's plain-centre fallback. These frozen-pane restrictions
apply only to canvas; print uses the sheet windows below.

## Print

Print preview and browser printing use the same mm DOM. The renderer owns text
placement and per-page gridline segments. Ordinary text is laid out once per
sheet/print region at that region's scale, then projected through maximal windows
of sheet-adjacent page columns. Repeated title columns join adjacent content;
disjoint title/content windows clip independently. Owners on another page or
outside the area can paint their intersecting text, without contributing cells,
fills, controls or objects. Vertical suppression uses the sheet boundary to the
right of each page column, including a disjoint repeat-title seam. The page frame,
horizontal lines, fills and explicit borders remain unchanged. Merged text stays
cell-local. Centre-across runs use the same resolver and plain-centre derivation
as canvas, over sheet-space mm boundaries and effective session facts. The
owner's text centres over the whole run, skipping hidden columns, even across
pages or print-area cuts and with an owner outside the page/area. Areas only
clip; repeated-column windows keep the sheet position. Excel evidence:
`excel/b1c2/FINDINGS.md` probes 1–4 and 7 (Excel 16 Mac, 2026-11-06).

A non-empty displayed owner hides boundaries throughout its run, even when text
fits, wraps, or paints nothing on a particular page. Painted overflow on either
side adds hidden boundaries beyond the run. An `=""` owner adds no span but
still owns followers; those followers block other text's overflow (the accepted
canvas deviation). Wrap uses the run width. Clip, merged, data-bar and icon-set
owners remain plain centre in their own cell. The same 256-physical-column run
cap applies; columns beyond it remain unowned.

Print content context searches at most 256 physical columns per side of each printed
column block (including hidden columns), keeping two left blockers and one
right blocker per visible printed row under the shared overflow blocking rule.
Non-blocking content, including hidden table headers, consumes no walk slots.
The reader indexes centre-across coordinates from the authored sparse records
already visited for printed formatted blanks (there is no public format-run
index), using sorted rows and sorted columns within each row, then checks their
effective read-model facts. Lookups visit only queried rows and bounded column
windows. Left context carries only unbroken followers from its retained owners,
including the preceding run needed to block the nearer content cell. The right
boundary walk starts only at an effective centre-across last visible area cell;
it carries the unbroken stretch, plus followers of the first right content
owner. Known runs use the owner's 256-physical-column cap, even when that owner
lies beyond the area. An ownerless boundary stretch retains at most 256 right
context columns and no left blanks. All followers share the context budget.
Formatted blanks inside the region are ordinary print cells.
Hidden/zero-width columns have no sheet width. The cap is shared with centre-across runs in core's sheet-text
constant. Excel has no such bound (owner-accepted divergence, 2026-11-06); ordinary canvas
overflow retains its separate 240px overscan bound, so print can show overflow from an
owner too far off-screen for the grid to paint. Context has its own materialization budget (defaulting to
the cell budget), and exceeding either rejects the entire preview.

The required host measurement port returns CSS pixels for the exact printed font
(family, scaled point size, weight and style). The browser adapter and DOM use the
same renderer font string; 96 CSS px/in converts to mm without another scale
factor. Default print text now uses the grid font. Canvas measurement versus DOM
shaping can differ by sub-pixel rounding. Too-wide right-aligned text blocked on
the left keeps its right anchor and shows its end, clipped at its own left edge,
in both canvas and print (Excel probe 9). Numeric values still reach this path
without width-based hashing or General rounding; only numbers retain the
leading-digit fallback, within the original clip and without a right rescan.
Ordinary page cells publish no text-placement fields; `page.texts` owns their
paint geometry. Merged cells retain a local `mergedText` model.

Hidden columns have zero print width and their content does not block overflow
(Excel probe 10). Canvas still blocks at a hidden column containing content;
this is a known canvas bug deferred to a follow-up slice.

Pre-existing limitations: print ignores indentLevel and does not pass hasCheckbox
to blocksTextOverflow. Canvas excludes vertically clipped lines from its span
union, whereas print may include all explicit lines.
