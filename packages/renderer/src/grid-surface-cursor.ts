export interface GridSurfaceCursorInput {
  bodyOverlayCursor: string | null;
  tableSelectionCursor: string | null;
}

export function resolveGridSurfaceCursor({
  bodyOverlayCursor,
  tableSelectionCursor,
}: GridSurfaceCursorInput): string | null {
  return bodyOverlayCursor ?? tableSelectionCursor;
}
