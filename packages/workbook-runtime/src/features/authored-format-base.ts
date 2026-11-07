import {resolveAuthoredCellFormat} from "@msheet/core/axis-formats";
import type {AxisFormatRun, CellFormat} from "@msheet/core/types";
import {readStoredCell, type CellStore, type CellPresence} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredCell} from "../model/workbook";

export interface AuthoredFormatSource {
  readonly cells: CellStore<AuthoredCell>;
  readonly rowFormats?: readonly Immutable<AxisFormatRun>[];
  readonly columnFormats?: readonly Immutable<AxisFormatRun>[];
}
/** The sole runtime application of R1, shared by reads and format writers. */
export function readAuthoredFormat(source: AuthoredFormatSource, row: number, col: number, record: CellPresence<AuthoredCell> = readStoredCell(source.cells, row, col)) {
  return record.present && recordMasksAxisFormat(record.value) ? record.value.format : axisBaseAt(source, row, col);
}
/** Any authored format, including the explicit-default {} marker, masks axes.
 * Value-only records still inherit. Sparse readers use this same R1 boundary. */
export function recordMasksAxisFormat(record: Immutable<AuthoredCell>) {
  return record.format !== undefined;
}
export function axisBaseAt(source: AuthoredFormatSource, row: number, col: number) {
  return resolveAuthoredCellFormat(undefined, source.rowFormats, source.columnFormats, row, col);
}
/** Empty cell formats mask non-empty axes; elsewhere absence stays sparse. */
export function settleRecordFormat(result: Immutable<CellFormat> | undefined, axisBase: Immutable<CellFormat> | undefined) {
  return result && Object.keys(result).length ? result : axisBase && Object.keys(axisBase).length ? {} : undefined;
}
