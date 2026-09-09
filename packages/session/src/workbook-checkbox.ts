import { ownData } from "@msheet/core/owned-data";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import { resolveMergeAnchor } from "@msheet/core/merges";
import type { CellCoord } from "@msheet/core/types";
import type { WorkbookCellSnapshot, WorkbookSnapshot } from "@msheet/workbook-runtime";

export interface WorkbookCheckboxCommand {
  readonly kind: "session.toggleCheckbox";
  readonly sheetId: string;
  readonly coord: Readonly<CellCoord>;
  readonly ruleId: string;
}

export function getWorkbookCheckboxReadModel(workbook: WorkbookSnapshot, sheetId: string, coord: Readonly<CellCoord>) {
  const metadata = workbook.sheets.find(sheet => sheet.id === sheetId);
  if (!metadata || !Number.isSafeInteger(coord.row) || !Number.isSafeInteger(coord.col) || coord.row < 0 || coord.col < 0
    || coord.row >= metadata.rows || coord.col >= metadata.columns) return null;
  const sheet = workbook.sheet(sheetId), anchor = resolveMergeAnchor(sheet, coord);
  return deriveWorkbookCheckboxReadModel(sheet.dataValidationRules ?? [], sheetId, anchor, workbook.cell(sheetId, anchor));
}

export function deriveWorkbookCheckboxReadModel(rules: NonNullable<ReturnType<WorkbookSnapshot["sheet"]>["dataValidationRules"]>,
  sheetId: string, anchor: Readonly<CellCoord>, cell: WorkbookCellSnapshot | undefined) {
  let rule: typeof rules[number] | undefined;
  for (let index = rules.length - 1; index >= 0; index--) {
    if (rules[index].ranges.some(range => isCoordInBounds(normalizeBounds(range), anchor))) {rule = rules[index]; break;}
  }
  if (!rule || rule.condition.kind !== "boolean" || rule.presentation && rule.presentation.kind !== "checkbox") return null;
  const blank = !cell || cell.input === "" && cell.value === null;
  const formula = cell?.source?.kind === "formula" || cell?.input.trimStart().startsWith("=");
  const value = !formula && typeof cell?.value === "boolean" ? cell.value : null;
  const state = blank ? "blank" : value === true ? "checked" : value === false ? "unchecked" : "invalid";
  const toggleCommand: WorkbookCheckboxCommand = {kind: "session.toggleCheckbox", sheetId, coord: anchor, ruleId: rule.id};
  return ownData({sheetId, coord: anchor, ruleId: rule.id, input: cell?.input ?? "", state, value, toggleCommand});
}
export type WorkbookCheckboxReadModel = NonNullable<ReturnType<typeof getWorkbookCheckboxReadModel>>;
