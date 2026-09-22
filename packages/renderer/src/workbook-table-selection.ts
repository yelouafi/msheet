import {getTableSelectionHit} from "./table-selection-hit-testing";
import {resolveGridTableSelectionCursor} from "./grid-interaction-intents";
import {getSheetPointFromGridPoint, type GridHitTestPoint} from "./grid-hit-testing";
import {hitTestWorkbookGridCell, type createWorkbookGridFrame} from "./workbook-grid-frame";

/** Pane-aware geometry only; interaction decides repeated-click selection. */
export function hitTestWorkbookTableSelection(frame: ReturnType<typeof createWorkbookGridFrame>, point: GridHitTestPoint | null) {
  if (!point || !hitTestWorkbookGridCell(frame, point)) return null;
  const input = {activeSheetId: frame.sheetId, layout: frame.frame.layout,
    point: getSheetPointFromGridPoint({point, renderTransaction: frame.frame.renderTransaction}), tables: frame.tableSelectionTables};
  const data = getTableSelectionHit(input);
  if (!data) return null;
  const full = getTableSelectionHit({...input, clickCount: 2})!;
  return {sheetId: frame.sheetId, data: {start: data.bounds.topLeft, end: data.bounds.bottomRight},
    full: {start: full.bounds.topLeft, end: full.bounds.bottomRight}, cursor: resolveGridTableSelectionCursor(data)};
}
