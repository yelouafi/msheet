import type {
  AutofillPlan,
  CellCoord,
  CellReadContext,
  CellReadModel,
  CellReadOptions,
  RectBounds,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function createGridCellReadContext(): CellReadContext {
  return session.createCellReadContext();
}

export function getGridCellReadModel(
  row: number,
  col: number,
  options?: CellReadOptions,
): CellReadModel {
  return session.getCellReadModel(row, col, options);
}

export function getGridCellReadModels(
  bounds: RectBounds,
  options?: CellReadOptions,
): CellReadModel[] {
  return session.getCellReadModels(bounds, options);
}

export function getGridAutofillPlan(target: CellCoord): AutofillPlan | null {
  return session.getAutofillPlan(target);
}

export function isGridCellSelected(row: number, col: number): boolean {
  return session.isCellSelected(row, col);
}

export function getGridClipboardMimeType(): string {
  return session.getClipboardMimeType();
}
