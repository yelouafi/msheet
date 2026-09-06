import type { ChartFillStyle, ChartLineStyle, ChartMarkerStyle, ChartSeriesStyle, ChartTextStyle, ChartAreaStyle, ChartStyleSpec } from "@msheet/core/types";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData, type Immutable } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";

type Schema<T> = {[K in keyof Required<T>]: (input: unknown, budget: CalculationBudget) => Immutable<T[K]>};
export function decodeDocumentChartRecord<T extends object>(input: unknown, schema: Schema<T>, budget: CalculationBudget) {
  const value = readDocumentRecord(input, Object.keys(schema)), output: Record<string, unknown> = Object.create(null);
  budget.charge("maxMaterializedCells", Object.keys(value).length);
  for (const key of Object.keys(schema) as (keyof T & string)[]) {
    if (value[key] !== undefined) output[key] = schema[key](value[key], budget);
  }
  return ownData(output as T);
}
function color(input: unknown) {
  const value = typeof input === "string" ? normalizeDocumentColor(input) : null;
  if (!value) throw new TypeError("Invalid chart color.");
  return value;
}
function positive(input: unknown) {
  if (typeof input !== "number" || !Number.isFinite(input) || input <= 0) throw new TypeError("Invalid chart size.");
  return input;
}
function ratio(input: unknown) {
  if (typeof input !== "number" || !Number.isFinite(input) || input < 0 || input > 1) throw new TypeError("Invalid chart transparency.");
  return input;
}
function boolean(input: unknown) {
  if (typeof input !== "boolean") throw new TypeError("Invalid chart boolean.");
  return input;
}
function text(input: unknown) {
  if (typeof input !== "string") throw new TypeError("Invalid chart text.");
  return input;
}
function enumeration<T extends string>(values: readonly T[]) {
  return (input: unknown): T => {
    if (typeof input !== "string" || !values.includes(input as T)) throw new TypeError("Invalid chart style option.");
    return input as T;
  };
}
export function decodeDocumentChartFill(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartFillStyle>(input, {color, transparency: ratio}, budget);
}
export function decodeDocumentChartLine(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartLineStyle>(input, {color, transparency: ratio, width: positive,
    dash: enumeration(["solid", "dash", "dot", "dashDot", "longDash"] as const)}, budget);
}
export function decodeDocumentChartMarker(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartMarkerStyle>(input, {fill: decodeDocumentChartFill, line: decodeDocumentChartLine, size: positive,
    shape: enumeration(["automatic", "circle", "dash", "diamond", "dot", "none", "plus", "square", "star", "triangle", "x"] as const)}, budget);
}
export function decodeDocumentChartSeriesStyle(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartSeriesStyle>(input, {color, fill: decodeDocumentChartFill, line: decodeDocumentChartLine, marker: decodeDocumentChartMarker}, budget);
}
export function decodeDocumentChartTextStyle(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartTextStyle>(input, {bold: boolean, italic: boolean, color, fontFamily: text, fontSize: positive}, budget);
}
export function decodeDocumentChartArea(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartAreaStyle>(input, {fill: decodeDocumentChartFill, line: decodeDocumentChartLine}, budget);
}
export function decodeDocumentChartStyle(input: unknown, budget: CalculationBudget) {
  return decodeDocumentChartRecord<ChartStyleSpec>(input, {chartArea: decodeDocumentChartArea, plotArea: decodeDocumentChartArea, palette: (input, budget) => {
    if (!Array.isArray(input)) throw new TypeError("Invalid chart palette.");
    budget.charge("maxMaterializedCells", input.length);
    const colors: string[] = [];
    for (let index = 0; index < input.length; index++) {
      const item = Object.getOwnPropertyDescriptor(input, String(index));
      if (!item || !("value" in item)) throw new TypeError("Invalid chart palette entry.");
      colors.push(color(item.value));
    }
    return colors;
  }}, budget);
}
