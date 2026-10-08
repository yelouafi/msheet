import { ownData } from "@msheet/core/owned-data";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Sheet-view controls describe explicit destinations and pane boundaries from
 * one captured session version. Hosts only render and dispatch the descriptors. */
export function getWorkbookToolbarSheetViewReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheetId = snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId);
  const {frozenRows, frozenColumns, showGridlines} = sheet;
  const enabled = !snapshot.editing, hasFrozenPanes = frozenRows > 0 || frozenColumns > 0;
  const freeze = (rows: number, cols: number) => ({kind: "sheet.setFreeze" as const, sheetId, rows, cols});
  return ownData({
    split: {enabled: !snapshot.editing || !hasFrozenPanes, prepareCommand: hasFrozenPanes ? freeze(0, 0) : null},
    freeze: {enabled, frozenRows, frozenColumns, hasFrozenPanes, options: [
      {id: "freeze-panes" as const, enabled, active: frozenRows > 0 && frozenColumns > 0,
        command: freeze(snapshot.selection.activeCell.row, snapshot.selection.activeCell.col)},
      {id: "freeze-top-row" as const, enabled, active: frozenRows === 1 && frozenColumns === 0, command: freeze(1, 0)},
      {id: "freeze-first-column" as const, enabled, active: frozenRows === 0 && frozenColumns === 1, command: freeze(0, 1)},
      {id: "unfreeze" as const, enabled: enabled && hasFrozenPanes, active: false, command: freeze(0, 0)},
    ]},
    gridlines: {enabled, checked: showGridlines, command: {kind: "sheet.setGridlines" as const, sheetId, visible: !showGridlines}},
  });
}
