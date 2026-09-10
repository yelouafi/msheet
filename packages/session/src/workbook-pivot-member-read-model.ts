import type {CellRange} from "@msheet/core/types";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
/** Visible-range spreadsheet meaning only; panes and pixels belong to renderer. */
export function getWorkbookPivotMemberReadModels(snapshot: WorkbookSessionSnapshot, range: CellRange) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, protection = workbook.sheet(sheetId).protection;
  const enabled = !snapshot.editing && !snapshot.formatPainter && workbook.sheets.some(sheet => sheet.id === sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.pivotTables);
  return ownData(workbook.pivotMemberControls(sheetId, range).map(member => ({...member, enabled,
    command: {kind: "session.setPivotMemberExpanded", pivotId: member.pivotId, sheetId, expectedRevision: workbook.revision,
      axis: member.axis, memberId: member.memberId, expanded: !member.expanded} satisfies WorkbookPivotEditorCommand})));
}
