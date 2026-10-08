import { ownData } from "@msheet/core/owned-data";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import {
  getSheetTabsReadModel,
  getSheetTabColorReadModel,
  getSheetVisibilityReadModel,
  getMoveCopySheetReadModel,
} from "./sheet-read-models";

/** Sheet-tab meaning from a single captured session version. */
export function getWorkbookSheetTabsReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheets = snapshot.workbook.sheets.map(sheet => ({...sheet, tabColor: snapshot.workbook.sheet(sheet.id).tabColor}));
  const names = new Set(sheets.map(sheet => sheet.name.toLowerCase()));
  const reservedName = snapshot.workbook.settings.workbookName;
  if (reservedName) names.add(reservedName.toLowerCase());
  let number = sheets.length + 1;
  while (names.has(`sheet${number}`)) number++;
  return ownData({
    suggestedNewSheetName: `Sheet${number}`,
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

/** Plain commands and availability for a visible sheet, without activating it. */
export function getWorkbookSheetManagementReadModel(snapshot: WorkbookSessionSnapshot, sheetId = snapshot.activeSheetId) {
  const sheets = snapshot.workbook.sheets;
  const index = sheets.findIndex(sheet => sheet.id === sheetId), sheet = sheets[index];
  if (!sheet || sheet.visibility === "hidden") return null;
  const visible = sheets.filter(sheet => sheet.visibility === "visible"), visibleIndex = visible.findIndex(sheet => sheet.id === sheetId);
  const enabled = !snapshot.editing;
  return ownData({sheetId, name: sheet.name, enabled,
    color: snapshot.workbook.sheet(sheetId).tabColor ?? null,
    colorCommand: {kind: "sheet.setTabColor" as const, sheetId, color: snapshot.workbook.sheet(sheetId).tabColor ?? null},
    deleteCommand: enabled && visible.length > 1 ? {kind: "sheet.delete" as const, sheetId} : null,
    renameCommand: {kind: "sheet.rename" as const, sheetId, name: sheet.name},
    duplicateCommand: {kind: "session.duplicateSheet" as const, sheetId, beforeSheetId: sheets[index + 1]?.id ?? null},
    hideCommand: enabled && visible.length > 1 ? {kind: "sheet.setVisibility" as const, sheetId, visibility: "hidden" as const} : null,
    moveLeftCommand: enabled && visibleIndex > 0 ? {kind: "sheet.moveBefore" as const, sheetId, beforeSheetId: visible[visibleIndex - 1].id} : null,
    moveRightCommand: enabled && visibleIndex < visible.length - 1 ? {kind: "sheet.moveBefore" as const, sheetId, beforeSheetId: visible[visibleIndex + 2]?.id ?? null} : null,
    hiddenSheets: sheets.filter(sheet => sheet.visibility === "hidden").map(sheet => ({id: sheet.id, name: sheet.name,
      command: {kind: "sheet.setVisibility" as const, sheetId: sheet.id, visibility: "visible" as const}})),
  });
}
