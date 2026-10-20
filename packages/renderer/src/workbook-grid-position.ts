import type {GridSplitPaneId, GridSplitPaneScrollPositions} from "./split-pane-view-model";

export interface WorkbookGridSheetPosition {
  readonly scrollLeft: number;
  readonly scrollTop: number;
  readonly split?: {readonly horizontal: boolean; readonly vertical: boolean; readonly activePaneId: GridSplitPaneId; readonly scrolls: GridSplitPaneScrollPositions};
}
export type WorkbookGridPositions = Readonly<Record<string, WorkbookGridSheetPosition>>;
const paneIds: GridSplitPaneId[] = ["single", "top", "bottom", "left", "right", "top-left", "top-right", "bottom-left", "bottom-right"];

/** Normalize syntax here; only a real renderer frame can clamp geometry. */
export function readWorkbookGridPositions(input: unknown): WorkbookGridPositions {
  const result: Record<string, WorkbookGridSheetPosition> = Object.create(null);
  const position = (value: unknown): {scrollLeft: number; scrollTop: number} | null => {
    const p = value as WorkbookGridSheetPosition | null;
    return p && Number.isFinite(p.scrollLeft) && p.scrollLeft >= 0 && Number.isFinite(p.scrollTop) && p.scrollTop >= 0
      ? {scrollLeft: p.scrollLeft, scrollTop: p.scrollTop} : null;
  };
  if (!input || typeof input !== "object" || Array.isArray(input)) return result;
  for (const [id, value] of Object.entries(input)) {
    const p = position(value); if (!p) continue;
    const split = (value as WorkbookGridSheetPosition).split;
    if (split && typeof split.horizontal === "boolean" && typeof split.vertical === "boolean" && paneIds.includes(split.activePaneId)) {
      const scrolls: GridSplitPaneScrollPositions = {};
      for (const id of paneIds) {const p = position(split.scrolls?.[id]); if (p) scrolls[id] = p;}
      result[id] = {...p, split: {horizontal: split.horizontal, vertical: split.vertical, activePaneId: split.activePaneId, scrolls}};
    } else result[id] = p;
  }
  return result;
}
