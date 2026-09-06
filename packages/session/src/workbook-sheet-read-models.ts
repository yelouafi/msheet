import { ownData } from "@msheet/core/owned-data";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import { getSheetTabsReadModel, getSheetTabColorReadModel, getSheetVisibilityReadModel, getMoveCopySheetReadModel } from "./sheet-read-models";

/** Sheet-tab meaning from a single captured session version. */
export function getWorkbookSheetTabsReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheets = snapshot.workbook.sheets.map(sheet => ({...sheet, tabColor: snapshot.workbook.sheet(sheet.id).tabColor}));
  return ownData({
    ...getSheetTabsReadModel(sheets, snapshot.activeSheetId),
    ...getSheetVisibilityReadModel(sheets),
  });
}
export function getWorkbookSheetTabColorReadModel(snapshot: WorkbookSessionSnapshot, sheetId: string) {
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === sheetId);
  return ownData(getSheetTabColorReadModel(sheet ? [{...sheet, tabColor: snapshot.workbook.sheet(sheetId).tabColor}] : [], sheetId));
}
export function getWorkbookMoveCopySheetReadModel(snapshot: WorkbookSessionSnapshot, sheetId: string) {
  const model = getMoveCopySheetReadModel(snapshot.workbook.sheets, sheetId);
  if (!model) return null;
  const positions = model.positions.map(position => ({...position,
    moveCommand: {kind: "sheet.moveBefore" as const, sheetId, beforeSheetId: position.beforeSheetId ?? null},
    copyCommand: {kind: "session.duplicateSheet" as const, sheetId, beforeSheetId: position.beforeSheetId ?? null},
  }));
  const defaultPosition = model.defaultTargetIndex === 0 ? positions[0] : positions[positions.length - 1];
  return ownData({...model, positions, defaultMoveCommand: defaultPosition.moveCommand, defaultCopyCommand: defaultPosition.copyCommand});
}
