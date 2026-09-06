import type { ChartSheetObjectSpec } from "../model/chart";
import type { ChartAxesSpec, ChartAxisSpec, ChartDataLabelsSpec, ChartDataOptions, ChartGridlineStyle, ChartLegendSpec, ChartTextSpec, ChartTitleOptions } from "@msheet/core/types";
import { decodeDocumentChartRecord as record, decodeDocumentChartLine, decodeDocumentChartTextStyle } from "./document-chart-style";
import { decodeDocumentChartCell } from "./document-chart-source";
import type { CalculationBudget } from "../model/calculation-limits";

const text = (input: unknown) => {if (typeof input !== "string") throw new TypeError("Invalid chart text."); return input;};
const boolean = (input: unknown) => {if (typeof input !== "boolean") throw new TypeError("Invalid chart flag."); return input;};
const finite = (input: unknown) => {if (typeof input !== "number" || !Number.isFinite(input)) throw new TypeError("Invalid chart number."); return input;};
const positive = (input: unknown) => {const value = finite(input); if (value <= 0) throw new TypeError("Invalid chart interval."); return value;};
const option = <T extends string>(options: readonly T[]) => (input: unknown): T => {
  if (typeof input !== "string" || !options.includes(input as T)) throw new TypeError("Invalid chart presentation option.");
  return input as T;
};
type Annotations = Pick<ChartSheetObjectSpec, "axes" | "legend" | "titleOptions" | "dataLabelOptions" | "dataOptions">;

/** Read exact presentation fields without clamping axes, dropping explicit
 * false flags or substituting defaults for absent labels/title settings. */
export function decodeDocumentChartAnnotations(input: unknown,
  sheets: Parameters<typeof decodeDocumentChartCell>[1], budget: CalculationBudget) {
  const cell = (input: unknown) => decodeDocumentChartCell(input, sheets);
  const textSpec = (input: unknown, budget: CalculationBudget) => record<ChartTextSpec>(input,
    {text, source: cell, style: decodeDocumentChartTextStyle}, budget);
  const gridlines = (input: unknown, budget: CalculationBudget) => record<ChartGridlineStyle>(input, {line: decodeDocumentChartLine}, budget);
  const axis = (input: unknown, budget: CalculationBudget) => record<ChartAxisSpec>(input, {
    axisType: option(["auto", "category", "date", "value"] as const),
    crossesAt: input => typeof input === "number" ? finite(input) : option(["auto", "maximum", "minimum", "zero"] as const)(input),
    labelRotation: input => {const value = finite(input); if (value < -90 || value > 90) throw new TypeError("Invalid chart label rotation."); return value;},
    logBase: input => {const value = finite(input); if (value <= 1) throw new TypeError("Invalid chart logarithm base."); return value;},
    logarithmic: boolean, reverse: boolean, majorUnit: positive, minorUnit: positive, maximum: finite, minimum: finite,
    majorGridlines: gridlines, minorGridlines: gridlines, numberFormat: text,
    position: option(["bottom", "left", "right", "top"] as const), title: textSpec,
  }, budget);
  return record<Annotations>(input, {
    axes: (input, budget) => record<ChartAxesSpec>(input, {primaryCategory: axis, primaryValue: axis, secondaryCategory: axis, secondaryValue: axis}, budget),
    legend: (input, budget) => record<ChartLegendSpec>(input, {overlay: boolean, position: option(["bottom", "left", "right", "top", "topRight"] as const), style: decodeDocumentChartTextStyle}, budget),
    titleOptions: (input, budget) => record<ChartTitleOptions>(input, {position: option(["above", "overlay"] as const), source: cell, style: decodeDocumentChartTextStyle}, budget),
    dataLabelOptions: (input, budget) => record<ChartDataLabelsSpec>(input, {numberFormat: text, separator: text,
      position: option(["auto", "bestFit", "callout", "center", "insideBase", "insideEnd", "outsideEnd"] as const),
      showCategoryName: boolean, showLegendKey: boolean, showPercentage: boolean, showSeriesName: boolean, showValue: boolean, style: decodeDocumentChartTextStyle}, budget),
    dataOptions: (input, budget) => record<ChartDataOptions>(input, {blankCellMode: option(["gap", "zero", "connect"] as const),
      includeFilteredRows: boolean, includeHiddenColumns: boolean, includeHiddenRows: boolean}, budget),
  }, budget);
}
