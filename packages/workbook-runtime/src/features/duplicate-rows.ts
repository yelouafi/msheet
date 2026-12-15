import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {RectBounds} from "@msheet/core/bounds";
import {translateFormulaReferences} from "@msheet/formula-language";
import {CellEditor, readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {PivotCalculationPlan} from "../internal/pivot-calculation-plan";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import type {StoredValue} from "../model/value";
import type {CalculationBudget} from "../model/calculation-limits";

function valueKey(value: Immutable<StoredValue>, locale: string, budget: CalculationBudget): string {
  if (value === null || value === "") return "blank:";
  if (typeof value === "string") {budget.charge("maxExpressionSteps", value.length); return `text:${value.toLocaleLowerCase(locale)}`;}
  if (typeof value === "boolean") return `boolean:${value}`;
  return value.kind === "number" ? `number:${value.value}` : `error:${value.type}`;
}

/** Stable first occurrence, using settled values and type-sensitive keys.
 * Column offsets refer to the complete body width, independent of selection order. */
export function* planUniqueRows(input: {
  readonly bounds: Immutable<RectBounds>;
  readonly columnIndexes: readonly number[];
  readonly locale: string;
  readonly cells: CellStore<AuthoredCell>;
  readonly calculated: CellStore<CalculatedCell>;
}, budget: CalculationBudget): PivotCalculationPlan<readonly number[]> {
  const seen = new Set<string>(), keepRows: number[] = [];
  for (let row = input.bounds.topLeft.row; row <= input.bounds.bottomRight.row; row++) {
    const keys: string[] = [];
    for (const offset of input.columnIndexes) {
      budget.charge("maxCellReads", 2);
      budget.charge("maxMaterializedCells", 1);
      const col = input.bounds.topLeft.col + offset;
      const authored = readStoredCell(input.cells, row, col), calculated = readStoredCell(input.calculated, row, col);
      const content = authored.present ? authored.value.content : undefined;
      if (content?.kind === "formula" && !calculated.present) throw new Error("Duplicate removal requires a settled formula result.");
      keys.push(valueKey(calculated.present ? calculated.value.value : content?.kind === "literal" ? content.value : null, input.locale, budget));
    }
    const key = JSON.stringify(keys);
    if (!seen.has(key)) {budget.charge("maxMaterializedCells", 1); seen.add(key); keepRows.push(row);}
    if ((row - input.bounds.topLeft.row + 1) % 128 === 0) yield;
  }
  return keepRows;
}

/** Compact cell-owned content and annotations only. Coordinate-owned rules and
 * borders remain anchored, as with the legacy Remove Duplicates operation. */
export function* planCompactRows(cells: CellStore<AuthoredCell>, bounds: Immutable<RectBounds>, keepRows: readonly number[],
  budget: CalculationBudget): PivotCalculationPlan<ReturnType<CellEditor<AuthoredCell>["finish"]>> {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>()), destinations = new Map<number, number>();
  for (let offset = 0; offset < keepRows.length; offset++) {
    budget.charge("maxMaterializedCells", 1); destinations.set(keepRows[offset], bounds.topLeft.row + offset);
  }
  let work = 0;
  for (const [row, col] of storedCellsInRange(cells, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    editor.delete(row, col);
    if (++work % 128 === 0) yield;
  }
  for (const [row, col, cell] of storedCellsInRange(cells, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    const destination = destinations.get(row);
    if (destination !== undefined) {
      budget.charge("maxMaterializedCells", 1);
      let next = cell;
      if (cell.content.kind === "formula" && destination !== row) {
        budget.charge("maxExpressionSteps", cell.content.formula.length);
        next = {...cell, content: {kind: "formula", formula: translateFormulaReferences(cell.content.formula, destination - row, 0)}};
      }
      editor.set(destination, col, next);
    }
    if (++work % 128 === 0) yield;
  }
  return editor.finish();
}
