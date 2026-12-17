import {normalizeWorksheetZoom, WORKSHEET_ZOOM_DEFAULT} from "@msheet/core/spreadsheet-defaults";
import type { CalculationBudget } from "../model/calculation-limits";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredSheet } from "../model/workbook";
import type { WorkbookCommand } from "../commands";
import type { CommandRejection } from "../command-rejection";
import { isValidWorksheetName } from "../model/sheet-name";

type SheetCommand = Extract<WorkbookCommand, { kind: "sheet.setVisibility" | "sheet.setZoom" | "sheet.setGridlines" | "sheet.setTabColor" | "sheet.setFreeze" }>;
type SheetPreparation = { readonly status: "prepared"; readonly sheet: Immutable<AuthoredSheet> } | CommandRejection;

function invalid(message: string): CommandRejection {
  return { status: "rejected", code: "invalidSheetCommand", message };
}

/** Sheet-only preparation: no workbook context, other stores or lifecycle. */
export function prepareSheetPresentation(sheet: Immutable<AuthoredSheet>, command: SheetCommand): SheetPreparation {
  switch (command.kind) {
    case "sheet.setVisibility":
      if (command.visibility !== "visible" && command.visibility !== "hidden") return invalid("Invalid sheet visibility.");
      return { status: "prepared", sheet: (sheet.visibility ?? "visible") === command.visibility
        ? sheet : ownData({ ...sheet, visibility: command.visibility }) };
    case "sheet.setZoom": {
      if (typeof command.zoom !== "number" || !Number.isFinite(command.zoom)) return invalid("Worksheet zoom must be a finite number.");
      const zoom = normalizeWorksheetZoom(command.zoom);
      if ((sheet.zoom ?? WORKSHEET_ZOOM_DEFAULT) === zoom) return {status: "prepared", sheet};
      const {zoom: _previous, ...rest} = sheet;
      return {status: "prepared", sheet: ownData(zoom === WORKSHEET_ZOOM_DEFAULT ? rest : {...rest, zoom})};
    }
    case "sheet.setGridlines":
      if (typeof command.visible !== "boolean") return invalid("Gridline visibility must be boolean.");
      return { status: "prepared", sheet: (sheet.showGridlines ?? true) === command.visible
        ? sheet : ownData({ ...sheet, showGridlines: command.visible }) };
    case "sheet.setTabColor": {
      const color = command.color === null ? undefined : normalizeDocumentColor(command.color);
      if (command.color !== null && !color) return invalid("Invalid sheet tab color.");
      if (sheet.tabColor === color) return { status: "prepared", sheet };
      const { tabColor: _previous, ...rest } = sheet;
      return { status: "prepared", sheet: ownData(color === undefined ? rest : { ...rest, tabColor: color }) };
    }
    case "sheet.setFreeze":
      if (!Number.isSafeInteger(command.rows) || command.rows < 0 || command.rows >= sheet.gridRows
        || !Number.isSafeInteger(command.cols) || command.cols < 0 || command.cols >= sheet.gridCols) {
        return invalid("Frozen pane counts must leave an unfrozen row and column.");
      }
      return { status: "prepared", sheet: (sheet.frozenRows ?? 0) === command.rows && (sheet.frozenColumns ?? 0) === command.cols
        ? sheet : ownData({ ...sheet, frozenRows: command.rows, frozenColumns: command.cols }) };
  }
}


export function prepareSheetCreation(input: {
  readonly id: string;
  readonly name: string;
  readonly existingNames: readonly string[];
  readonly grid: { readonly rows: number; readonly cols: number };
}): SheetPreparation {
  if (!isValidWorksheetName(input.name)) return invalid("Invalid worksheet name.");
  if (input.existingNames.some(name => name.toUpperCase() === input.name.toUpperCase())) {
    return { status: "rejected", code: "duplicateSheetName", message: "A worksheet with this name already exists." };
  }
  return { status: "prepared", sheet: ownData({
    id: input.id, name: input.name, gridRows: input.grid.rows, gridCols: input.grid.cols,
    cells: null, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
    visibility: "visible", showGridlines: true,
  }) };
}

export function prepareSheetOrder(previous: readonly string[], next: readonly string[]):
  { readonly status: "prepared"; readonly order: readonly string[] } | CommandRejection {
  if (!Array.isArray(next) || next.length !== previous.length || new Set(next).size !== previous.length
    || next.some(id => typeof id !== "string" || !previous.includes(id))) return invalid("Sheet order must contain each worksheet exactly once.");
  return { status: "prepared", order: next.every((id, index) => id === previous[index]) ? previous : ownData(next) };
}

/** Resolve relative movement against this candidate's order, preserving all other
 * identities. A null destination means the end; moving before oneself is a no-op. */
export function prepareSheetMove(previous: readonly string[], sheetId: string, beforeSheetId: string | null, budget: CalculationBudget):
  {readonly status: "prepared"; readonly order: readonly string[]} | CommandRejection {
  budget.charge("maxExpressionSteps", previous.length);
  if (typeof sheetId !== "string" || !previous.includes(sheetId))
    return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
  if (beforeSheetId !== null && (typeof beforeSheetId !== "string" || !previous.includes(beforeSheetId)))
    return {status: "rejected", code: "missingDestinationSheet", message: "The destination worksheet does not exist."};
  if (sheetId === beforeSheetId) return {status: "prepared", order: previous};
  budget.charge("maxMaterializedCells", previous.length);
  const order = previous.filter(id => id !== sheetId);
  order.splice(beforeSheetId === null ? order.length : order.indexOf(beforeSheetId), 0, sheetId);
  return {status: "prepared", order: order.every((id, index) => id === previous[index]) ? previous : ownData(order)};
}
