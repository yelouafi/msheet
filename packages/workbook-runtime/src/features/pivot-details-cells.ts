import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {PivotDrillThroughResult} from "@msheet/pivot";
import {CellEditor} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredCell} from "../model/workbook";
import type {StoredDomain, StoredValue} from "../model/value";
import type {CalculationBudget} from "../model/calculation-limits";

/** An extract is literal data, including strings that resemble formulas. */
export function preparePivotDetailsCells(details: Immutable<StoredDomain<Extract<PivotDrillThroughResult, {ok: true}>>>, budget: CalculationBudget) {
  const rows = details.records.length + 1, cols = details.fields.length;
  budget.charge("maxMaterializedCells", rows * cols);
  const editor = new CellEditor<AuthoredCell>(null, new PackedCellCodec<AuthoredCell>());
  function set(row: number, col: number, value: Immutable<StoredValue>) {
    budget.charge("maxExpressionSteps", 1);
    if (value === null) return;
    const input = typeof value === "string" ? value : typeof value === "boolean" ? value ? "TRUE" : "FALSE"
      : value.kind === "number" ? String(value.value) : value.type;
    editor.set(row, col, {content: {kind: "literal", input, value}, ...(row === 0 ? {format: {bold: true}} : {})});
  }
  details.fields.forEach((field, col) => set(0, col, field.name));
  details.records.forEach((record, row) => record.values.forEach((value, col) => set(row + 1, col, value)));
  return {...editor.finish(), requiredRows: rows, requiredCols: cols};
}
