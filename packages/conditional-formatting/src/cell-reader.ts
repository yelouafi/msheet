import { cellKey } from "@msheet/core/cell-address";
import type { DeepReadonly } from "@msheet/core/readonly";
import type { CellData, Worksheet } from "@msheet/core/types";
import type { ConditionalFormatEvaluationOptions } from "./types";

type ReadFailure = {failed: boolean; error?: unknown};
const readScopes = new WeakMap<ConditionalFormatEvaluationOptions, ReadFailure>();

/** Legacy formula evaluation catches host exceptions. Retain reader failures
 * for the duration of this synchronous evaluation so they cannot become an
 * ordinary false rule or a cached statistic. No snapshot data is mutated. */
export function withConditionalFormatReadScope<T>(options: ConditionalFormatEvaluationOptions,
  evaluate: (scoped: ConditionalFormatEvaluationOptions) => T): T {
  if ((!options.getCellData && !options.resolveTableReference && !options.reserveFormulaRange && !options.reserveStatistics
    && !options.resources && !options.createRandomSource && !options.resolveFormula && !options.resolveNameFormula
    && !options.isSheetFilterMode) || readScopes.has(options)) return evaluate(options);
  const scoped = {...options}, failure: ReadFailure = {failed: false};
  readScopes.set(scoped, failure);
  try {
    const result = evaluate(scoped);
    assertConditionalFormatReads(scoped);
    return result;
  } catch (error) {
    assertConditionalFormatReads(scoped);
    throw error;
  } finally {
    readScopes.delete(scoped);
  }
}

export function assertConditionalFormatReads(options: ConditionalFormatEvaluationOptions): void {
  const failure = readScopes.get(options);
  if (failure?.failed) throw failure.error;
}

export function readConditionalFormatCell(sheet: DeepReadonly<Worksheet>, row: number, col: number,
  options: ConditionalFormatEvaluationOptions): DeepReadonly<CellData> | undefined {
  return runConditionalFormatRead(options, () => options.getCellData ? options.getCellData(sheet.id, row, col) : sheet.cells[cellKey(row, col)]);
}

export function runConditionalFormatRead<T>(options: ConditionalFormatEvaluationOptions, read: () => T): T {
  assertConditionalFormatReads(options);
  try {
    return read();
  } catch (error) {
    const failure = readScopes.get(options);
    if (failure && !failure.failed) { failure.failed = true; failure.error = error; }
    throw error;
  }
}
