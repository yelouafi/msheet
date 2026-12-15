import {axisFormatsEqual} from "@msheet/core/axis-formats";
import type {AxisFormatRun} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import {decodeDocumentCellFormat} from "../model/authored-cell-format";
import type {CalculationBudget} from "../model/calculation-limits";
import {readDocumentRecord} from "../model/document-record";

/** Runs occupy worksheet space, never the finite materialized grid. Reject
 * noncanonical order/coverage instead of repairing persisted document input. */
export function decodeDocumentAxisFormats(input: unknown, axis: "row" | "column", limit: number, budget: CalculationBudget) {
  if (!Array.isArray(input) || input.length === 0) throw new TypeError("Invalid document axis formats.");
  budget.charge("maxMaterializedCells", input.length);
  const runs: Immutable<AxisFormatRun>[] = [];
  for (let index = 0; index < input.length; index++) {
    budget.charge("maxExpressionSteps", 1);
    const entry = Object.getOwnPropertyDescriptor(input, String(index));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid document axis format entry.");
    const run = readDocumentRecord(entry.value, ["start", "end", "format"]);
    if (![run.start, run.end].every(value => typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && value < limit)
      || (run.start as number) > (run.end as number)) throw new TypeError("Invalid document axis format bounds.");
    const format = decodeDocumentCellFormat(run.format);
    if (!format || axis === "column" && !Object.keys(format).length || format.align === "centerAcrossSelection") throw new TypeError("Invalid document axis format.");
    const start = run.start as number, end = run.end as number, previous = runs[runs.length - 1];
    if (previous && (previous.end >= start || previous.end + 1 === start && axisFormatsEqual(previous.format, format)))
      throw new TypeError("Document axis formats must be canonical.");
    runs.push(ownData({start, end, format}));
  }
  return ownData(runs);
}
