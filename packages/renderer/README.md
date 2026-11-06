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
no suppression. This does not expand the owner search.

Known cache gaps, outside B0: incremental scrolling can retain an owner's text
after the owner leaves the window; its suppressed gridlines now remain with that
cached text until a full repaint. Leading outer sheet edges can also differ
between incremental and full paints: restoring a cleared first row/column adds
its top/left grid segment, while the full pass only draws bottom/right segments.
The pixel comparisons for B0 exercise interior scroll positions.

## Centre across selection

B1a preserves centre-across alignment and displays it as plain centre within the
cell on canvas, in the editor and in print. Run geometry arrives in B1b; no
centre-across run resolution is performed yet.

## Print

Print preview and printed gridline suppression are deferred to B0b, alongside
B1's print read-model work. B0 changes canvas only. The per-row painted-span to
hidden-boundary conversion can also serve centre-across runs.
