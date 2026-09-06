/** Metadata captured in workbook order. No mutation or session context. */
export interface SheetReadMetadata {
  readonly id: string;
  readonly name: string;
  readonly visibility?: "visible" | "hidden";
  readonly tabColor?: string | null;
}

export interface SpreadsheetSheetTabViewModel {
  color?: string;
  id: string;
  name: string;
}

export interface SpreadsheetSheetTabsViewModel {
  activeSheetId: string;
  sheetTabs: SpreadsheetSheetTabViewModel[];
}

export interface SpreadsheetHiddenSheetReadModel {
  id: string;
  name: string;
}

export interface SpreadsheetSheetVisibilityReadModel {
  canHideSheet: boolean;
  hiddenSheets: SpreadsheetHiddenSheetReadModel[];
}

export interface SpreadsheetSheetTabColorReadModel {
  color?: string;
  sheetId: string;
  sheetName: string;
}

export interface SpreadsheetSheetPositionReadModel {
  beforeSheetId?: string;
  beforeSheetName?: string;
  targetIndex: number;
}

export interface SpreadsheetMoveCopySheetReadModel {
  canMove: boolean;
  defaultTargetIndex: number;
  positions: SpreadsheetSheetPositionReadModel[];
  sheetId: string;
  sheetName: string;
}

export function getSheetTabsReadModel(sheets: readonly SheetReadMetadata[], activeSheetId: string): SpreadsheetSheetTabsViewModel {
  return {activeSheetId, sheetTabs: sheets.filter(sheet => sheet.visibility !== "hidden").map(sheet => ({
    id: sheet.id, name: sheet.name, ...(sheet.tabColor ? {color: sheet.tabColor} : {}),
  }))};
}

export function getSheetTabColorReadModel(sheets: readonly SheetReadMetadata[], sheetId: string): SpreadsheetSheetTabColorReadModel | null {
  const sheet = sheets.find(sheet => sheet.id === sheetId);
  return sheet ? {sheetId, sheetName: sheet.name, color: sheet.tabColor ?? undefined} : null;
}

export function getSheetVisibilityReadModel(sheets: readonly SheetReadMetadata[]): SpreadsheetSheetVisibilityReadModel {
  return {canHideSheet: sheets.filter(sheet => sheet.visibility !== "hidden").length > 1,
    hiddenSheets: sheets.filter(sheet => sheet.visibility === "hidden").map(({id, name}) => ({id, name}))};
}

export function getMoveCopySheetReadModel(sheets: readonly SheetReadMetadata[], sheetId: string): SpreadsheetMoveCopySheetReadModel | null {
  const sheet = sheets.find(sheet => sheet.id === sheetId);
  if (!sheet || sheet.visibility === "hidden") return null;
  const visible = sheets.flatMap((sheet, targetIndex) => sheet.visibility === "hidden" ? [] : [{sheet, targetIndex}]);
  return {canMove: visible.length > 1,
    defaultTargetIndex: visible.length === 1 || visible.at(-1)?.sheet.id !== sheetId ? sheets.length : 0,
    positions: [...visible.map(({sheet, targetIndex}) => ({beforeSheetId: sheet.id, beforeSheetName: sheet.name, targetIndex})),
      {targetIndex: sheets.length}], sheetId, sheetName: sheet.name};
}
