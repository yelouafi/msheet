/** Metadata captured in workbook order. No mutation or session context. */
export interface SheetReadMetadata {
  readonly id: string;
  readonly name: string;
  readonly visibility?: "visible" | "hidden";
  readonly tabColor?: string | null;
}

export interface SheetTabReadModel {
  color?: string;
  id: string;
  name: string;
}

export interface SheetTabsReadModel {
  activeSheetId: string;
  sheetTabs: SheetTabReadModel[];
}

export interface HiddenSheetReadModel {
  id: string;
  name: string;
}

export interface SheetVisibilityReadModel {
  canHideSheet: boolean;
  hiddenSheets: HiddenSheetReadModel[];
}

export interface SheetTabColorReadModel {
  color?: string;
  sheetId: string;
  sheetName: string;
}

export interface SheetPositionReadModel {
  beforeSheetId?: string;
  beforeSheetName?: string;
  targetIndex: number;
}

export interface MoveCopySheetReadModel {
  canMove: boolean;
  defaultTargetIndex: number;
  positions: SheetPositionReadModel[];
  sheetId: string;
  sheetName: string;
}

export function getSheetTabsReadModel(sheets: readonly SheetReadMetadata[], activeSheetId: string): SheetTabsReadModel {
  return {activeSheetId, sheetTabs: sheets.filter(sheet => sheet.visibility !== "hidden").map(sheet => ({
    id: sheet.id, name: sheet.name, ...(sheet.tabColor ? {color: sheet.tabColor} : {}),
  }))};
}

export function getSheetTabColorReadModel(sheets: readonly SheetReadMetadata[], sheetId: string): SheetTabColorReadModel | null {
  const sheet = sheets.find(sheet => sheet.id === sheetId);
  return sheet ? {sheetId, sheetName: sheet.name, color: sheet.tabColor ?? undefined} : null;
}

export function getSheetVisibilityReadModel(sheets: readonly SheetReadMetadata[]): SheetVisibilityReadModel {
  return {canHideSheet: sheets.filter(sheet => sheet.visibility !== "hidden").length > 1,
    hiddenSheets: sheets.filter(sheet => sheet.visibility === "hidden").map(({id, name}) => ({id, name}))};
}

export function getMoveCopySheetReadModel(sheets: readonly SheetReadMetadata[], sheetId: string): MoveCopySheetReadModel | null {
  const sheet = sheets.find(sheet => sheet.id === sheetId);
  if (!sheet || sheet.visibility === "hidden") return null;
  const visible = sheets.flatMap((sheet, targetIndex) => sheet.visibility === "hidden" ? [] : [{sheet, targetIndex}]);
  return {canMove: visible.length > 1,
    defaultTargetIndex: visible.length === 1 || visible.at(-1)?.sheet.id !== sheetId ? sheets.length : 0,
    positions: [...visible.map(({sheet, targetIndex}) => ({beforeSheetId: sheet.id, beforeSheetName: sheet.name, targetIndex})),
      {targetIndex: sheets.length}], sheetId, sheetName: sheet.name};
}
