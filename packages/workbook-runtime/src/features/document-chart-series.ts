import type { ChartSeriesSpec } from "../model/chart";
import type { ChartType } from "@msheet/core/types";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData, type Immutable } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentChartCell, decodeDocumentChartRange } from "./document-chart-source";
import { decodeDocumentChartSeriesStyle } from "./document-chart-style";

export const documentChartTypes: readonly ChartType[] = Object.freeze(["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble"]);
const fields = {axisGroup: true, bubbleSizeSource: true, chartType: true, color: true, name: true, nameSource: true,
  semanticKey: true, sourceIndex: true, sourceLine: true, style: true, valuesSource: true, xValuesSource: true} satisfies Record<keyof ChartSeriesSpec, true>;

/** Series metadata stays in authored order, including repeated references and
 * presentation keys. Source-driven category/series mapping is derived later. */
export function decodeDocumentChartSeries(input: unknown,
  sheets: Parameters<typeof decodeDocumentChartRange>[1], budget: CalculationBudget) {
  if (!Array.isArray(input)) throw new TypeError("Invalid chart series list.");
  budget.charge("maxMaterializedCells", input.length);
  const series: Immutable<ChartSeriesSpec>[] = [];
  for (let index = 0; index < input.length; index++) {
    const entry = Object.getOwnPropertyDescriptor(input, String(index));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid chart series entry.");
    const value = readDocumentRecord(entry.value, Object.keys(fields)), item: ChartSeriesSpec = {};
    if (value.axisGroup !== undefined) {
      if (value.axisGroup !== "primary" && value.axisGroup !== "secondary") throw new TypeError("Invalid chart axis group.");
      item.axisGroup = value.axisGroup;
    }
    if (value.chartType !== undefined) {
      if (typeof value.chartType !== "string" || !documentChartTypes.includes(value.chartType as ChartType)) throw new TypeError("Invalid series chart type.");
      item.chartType = value.chartType as ChartType;
    }
    for (const field of ["name", "semanticKey"] as const) if (value[field] !== undefined) {
      if (typeof value[field] !== "string") throw new TypeError("Invalid chart series text.");
      item[field] = value[field];
    }
    if (value.sourceIndex !== undefined) {
      if (typeof value.sourceIndex !== "number" || !Number.isSafeInteger(value.sourceIndex) || value.sourceIndex < 0) throw new TypeError("Invalid chart source index.");
      item.sourceIndex = value.sourceIndex;
    }
    if (value.color !== undefined) {
      const color = typeof value.color === "string" ? normalizeDocumentColor(value.color) : null;
      if (!color) throw new TypeError("Invalid chart series color.");
      item.color = color;
    }
    for (const field of ["sourceLine", "bubbleSizeSource", "valuesSource", "xValuesSource"] as const) {
      if (value[field] !== undefined) {
        if (field === "sourceLine") readDocumentRecord(value[field], ["sheetId", "range"]);
        item[field] = decodeDocumentChartRange(value[field], sheets, budget);
      }
    }
    if (value.nameSource !== undefined) item.nameSource = decodeDocumentChartCell(value.nameSource, sheets);
    if (value.style !== undefined) item.style = decodeDocumentChartSeriesStyle(value.style, budget);
    series.push(ownData(item));
  }
  return ownData(series);
}
