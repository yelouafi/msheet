import type {CellCoord} from "@msheet/core/types";
import {ownData} from "@msheet/core/owned-data";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookPivotDetailsCommand {
  readonly kind: "session.showPivotDetails";
  readonly expectedRevision: number;
  readonly sheetId: string;
  readonly cell: Readonly<CellCoord>;
  readonly sheetName: string;
}

/** Menu eligibility reads the selected published value, without extracting rows. */
export function getWorkbookPivotDetailsReadModel(snapshot: WorkbookSessionSnapshot) {
  let enabled = false;
  if (!snapshot.editing && snapshot.selection.ranges.length === 1) {
    try {enabled = snapshot.workbook.canShowPivotDetails(snapshot.activeSheetId, snapshot.selection.activeCell);}
    catch (error) {if (!(error instanceof CalculationLimitError)) throw error;}
  }
  const names = new Set(snapshot.workbook.sheets.map(sheet => sheet.name.toUpperCase()));
  if (snapshot.workbook.settings.workbookName) names.add(snapshot.workbook.settings.workbookName.toUpperCase());
  let index = 1; while (names.has(`DETAILS ${index}`)) index++;
  const command: WorkbookPivotDetailsCommand | null = enabled ? {kind: "session.showPivotDetails",
    expectedRevision: snapshot.workbook.revision, sheetId: snapshot.activeSheetId,
    cell: snapshot.selection.activeCell, sheetName: `Details ${index}`} : null;
  return ownData({enabled, command});
}
