import type { CellCoord, ConcreteCellFormat, SpreadsheetTable, WorksheetFilterSort } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { normalizeWorksheetColor } from "@msheet/core/worksheet-filters";
import { readStoredCell, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { StoredValue } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";

function compareValues(left: Immutable<StoredValue>, right: Immutable<StoredValue>, direction: "asc" | "desc", collator: Intl.Collator): number {
  const blank = (value: Immutable<StoredValue>) => value === null || value === "";
  if (blank(left) || blank(right)) return blank(left) === blank(right) ? 0 : blank(left) ? 1 : -1;
  const rank = (value: Immutable<StoredValue>) => typeof value === "object" && value?.kind === "number" ? 0 : typeof value === "string" ? 1 : typeof value === "boolean" ? 2 : 3;
  if (rank(left) !== rank(right)) return rank(left) - rank(right);
  let comparison: number;
  if (typeof left === "object" && left?.kind === "number" && typeof right === "object" && right?.kind === "number") comparison = left.value < right.value ? -1 : left.value > right.value ? 1 : 0;
  else if (typeof left === "boolean" && typeof right === "boolean") comparison = Number(left) - Number(right);
  else comparison = collator.compare(typeof left === "object" && left?.kind === "error" ? left.type : String(left ?? ""), typeof right === "object" && right?.kind === "error" ? right.type : String(right ?? ""));
  return direction === "asc" ? comparison : -comparison;
}

/** Capture each key once, then compute destination-to-source row order without
 * modifying any cells. Bounds describe the exact body to permute, not headers. */
export function prepareRowSortPlan(input: {
  readonly range: {readonly start: CellCoord; readonly end: CellCoord};
  readonly grid: {readonly rows: number; readonly cols: number};
  readonly keys: readonly Immutable<WorksheetFilterSort>[];
  /** Sorted body rows from the row-visibility owner. */
  readonly visibleRows: readonly number[];
  readonly locale: string;
  readonly cells: CellStore<AuthoredCell>;
  readonly calculated: CellStore<CalculatedCell>;
  /** Only tables on the captured worksheet; no workbook lookup authority. */
  readonly tables?: readonly Immutable<SpreadsheetTable>[];
  readonly readEffectiveFormat?: (row: number, col: number) => Immutable<ConcreteCellFormat> | undefined;
}, budget: CalculationBudget) {
  const valid = (coord: CellCoord) => coord && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col)
    && coord.row >= 0 && coord.col >= 0 && coord.row < input.grid.rows && coord.col < input.grid.cols;
  if (!input.range || !valid(input.range.start) || !valid(input.range.end)) throw new TypeError("Sort range must be inside the worksheet.");
  const bounds = normalizeBounds(input.range);
  if (!Array.isArray(input.keys) || !input.keys.length) throw new TypeError("Expected sort keys.");
  const columns = new Set<number>();
  const keys: WorksheetFilterSort[] = input.keys.map((key: Immutable<WorksheetFilterSort>) => {
    if (!key || !Number.isSafeInteger(key.col) || key.col < bounds.topLeft.col || key.col > bounds.bottomRight.col || columns.has(key.col)) throw new TypeError("Sort keys require distinct in-range columns.");
    columns.add(key.col);
    if (key.kind === "value") {
      if (key.order !== "asc" && key.order !== "desc") throw new TypeError("Invalid sort direction.");
      return {kind: "value" as const, col: key.col, order: key.order};
    }
    if (key.kind !== "color" || key.target !== "bgColor" && key.target !== "textColor") throw new TypeError("Invalid color sort target.");
    const color = normalizeDocumentColor(key.color);
    if (key.color !== undefined && color === undefined) throw new TypeError("Invalid sort color.");
    return {kind: "color" as const, col: key.col, target: key.target, ...(color === undefined ? {} : {color})};
  });
  const rows = bounds.bottomRight.row - bounds.topLeft.row + 1;
  budget.charge("maxMaterializedCells", input.visibleRows.length * keys.length + rows);
  const collator = new Intl.Collator(input.locale, {numeric: true, sensitivity: "base"});
  type Captured = {value: Immutable<StoredValue>; format?: Immutable<ConcreteCellFormat>};
  const captured: {row: number; keys: Captured[]}[] = input.visibleRows.map(row => {
    return {row, keys: keys.map(key => {
      budget.charge("maxCellReads", 1);
      const authored = readStoredCell<AuthoredCell>(input.cells, row, key.col);
      const calculated = readStoredCell<CalculatedCell>(input.calculated, row, key.col);
      const content = authored.present ? authored.value.content : undefined;
      if (content?.kind === "formula" && !calculated.present) throw new Error("Sort input has no candidate formula result.");
      let format: Immutable<ConcreteCellFormat> | undefined;
      if (key.kind === "color") {
        if (!input.readEffectiveFormat) throw new TypeError("Color sorting requires a candidate-bound effective format reader.");
        format = input.readEffectiveFormat(row, key.col);
      }
      return {value: calculated.present ? calculated.value.value : content?.kind === "literal" ? content.value : null,
        ...(format ? {format} : {})};
    })};
  });
  captured.sort((left, right) => {
    for (let index = 0; index < keys.length; index++) {
      budget.charge("maxDependencyEdges", 1);
      const key = keys[index], a = left.keys[index], b = right.keys[index];
      const comparison = key.kind === "value" ? compareValues(a.value, b.value, key.order, collator)
        : Number(normalizeWorksheetColor(b.format?.[key.target]) === normalizeWorksheetColor(key.color)) - Number(normalizeWorksheetColor(a.format?.[key.target]) === normalizeWorksheetColor(key.color));
      if (comparison) return comparison;
    }
    return left.row - right.row;
  });
  const sourceRows = Array.from({length: rows}, (_, offset) => bounds.topLeft.row + offset);
  for (let index = 0; index < input.visibleRows.length; index++) {
    sourceRows[input.visibleRows[index] - bounds.topLeft.row] = captured[index].row;
  }
  return ownData({bounds, keys, sourceRows, changed: sourceRows.some((row, index) => row !== bounds.topLeft.row + index)});
}
