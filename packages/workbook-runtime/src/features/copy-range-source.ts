import {readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {isCoordInBounds, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import {CellEditor, readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {ownData, type Immutable} from "../internal/owned-data";
import type {AuthoredCell, CalculatedCell, CellContent} from "../model/workbook";
import type {GeneratedCell, GeneratedSheet} from "../model/generated-sheet";
import type {StoredValue} from "../model/value";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";

function literal(value: Immutable<StoredValue>): Immutable<CellContent> {
  const input = value === null ? "" : typeof value === "string" ? value : typeof value === "boolean" ? value ? "TRUE" : "FALSE"
    : value.kind === "number" ? String(value.value) : value.type;
  return ownData({kind: "literal", value, input});
}

/** Captured source content for rich copy. Generated owners become literals;
 * children whose formula anchor is copied remain blank so the new formula can
 * spill. Sparse owner scans also cover authored records under blank Pivot cells. */
export function prepareCopyRangeSource(input: AuthoredFormatSource & {
  readonly cells: CellStore<AuthoredCell>; readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>; readonly rows: number; readonly cols: number;
}, bounds: Immutable<RectBounds>, budget: CalculationBudget): CellStore<AuthoredCell> {
  getCopyRangeGeometry(input, input, bounds, bounds.topLeft);
  const {topLeft: from, bottomRight: through} = bounds;
  const editor = new CellEditor<AuthoredCell>(input.cells, new PackedCellCodec<AuthoredCell>());
  const visit = () => budget.charge("maxCellReads", 1);
  const covered = (row: number, col: number) => {
    for (const region of input.generated?.regions ?? []) {
      budget.charge("maxCellReads", 1);
      if (isCoordInBounds(normalizeBounds(region.range), {row, col})) return true;
    }
    return false;
  };
  const install = (row: number, col: number, value: Immutable<StoredValue>, displayFormat?: string, indentLevel?: number) => {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const cell = readStoredCell(input.cells, row, col);
    const {content: _content, ...metadata} = cell.present ? cell.value : {content: literal(null)};
    editor.set(row, col, ownData({...metadata, content: literal(value),
      ...(displayFormat === undefined && indentLevel === undefined ? {} : {format: {...readAuthoredFormat(input, row, col, cell),
        ...(displayFormat === undefined ? {} : {displayFormat}), ...(indentLevel === undefined ? {} : {indent: indentLevel})}})}));
  };
  for (const [row, col] of storedCellsInRange(input.cells, from.row, from.col, through.row, through.col, visit))
    if (covered(row, col)) install(row, col, null);
  for (const [row, col, cell] of storedCellsInRange(input.calculated, from.row, from.col, through.row, through.col, visit)) {
    if (covered(row, col)) continue;
    if (cell.spill?.kind === "child") install(row, col, isCoordInBounds(bounds, cell.spill.anchor) ? null : cell.value);
  }
  for (const [row, col, cell] of storedCellsInRange<GeneratedCell>(input.generated?.cells ?? null, from.row, from.col, through.row, through.col, visit))
    install(row, col, cell.value, cell.displayFormat, cell.indentLevel);
  return editor.finish().cells;
}
