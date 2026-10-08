import {ownData, type Immutable} from "@msheet/core/owned-data";
import {normalizeChartSeriesCombination, getChartSeriesCapabilities} from "@msheet/charts";
import type {ChartSeriesSpec} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {ChartSeriesStyle} from "@msheet/core/types";
type Fields = Pick<ChartSeriesSpec, "name" | "color" | "style" | "axisGroup" | "chartType">;
export type WorkbookChartSeriesPresentationPatch = {[Key in keyof Fields]?: Fields[Key] | null} & {readonly stylePatch?: ChartSeriesStyle};
export interface WorkbookChartSeriesPresentationCommand {
  readonly kind: "session.patchChartSeriesPresentation";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly target: {readonly kind: "series"; readonly index: number} | {readonly kind: "pivot"; readonly semanticKey: string};
  readonly patch: WorkbookChartSeriesPresentationPatch;
}
const fields = new Set(["name", "color", "style", "axisGroup", "chartType"]);
export function prepareWorkbookChartSeriesPresentation(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookChartSeriesPresentationCommand) {
  const rejected = (message: string) => ({status: "rejected" as const, code: "invalidChartSeries", message});
  const object = workbook.object(command.objectId);
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId
    || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return rejected("The chart is no longer available on this worksheet.");
  if (!command.patch || typeof command.patch !== "object" || Array.isArray(command.patch)) return rejected("Expected a series presentation patch.");
  const chart = object.chart ?? {}, definitions = workbook.chartSeriesDefinitions(object.id)!;
  const series = [...definitions.series];
  let index: number;
  if (definitions.kind === "pivot") {
    if (command.target?.kind !== "pivot" || !command.target.semanticKey) return rejected("Pivot series require a semantic identity.");
    const key = command.target.semanticKey;
    index = series.findIndex(spec => spec.semanticKey === key);
    if (index < 0) {
      if (!workbook.chartData(object.id, "unfiltered")?.series.some(spec => spec.semanticKey === key)) return rejected("The Pivot series is no longer available.");
      index = series.length; series.push({semanticKey: key});
    }
  } else {
    if (command.target?.kind !== "series" || !Number.isSafeInteger(command.target.index)) return rejected("Expected a chart series index.");
    index = command.target.index;
    if (index < 0 || index >= series.length || definitions.implicitBubblePresentationIndex !== null && index !== definitions.implicitBubblePresentationIndex)
      return rejected("The chart series is no longer available.");
  }
  let next: Immutable<ChartSeriesSpec> = series[index];
  for (const [key, value] of Object.entries(command.patch)) {
    if (key === "stylePatch") {
      if (!value || typeof value !== "object" || Array.isArray(value)) return rejected("Expected a chart style patch.");
      const merge = (base: unknown, patch: unknown): unknown => {
        if (!patch || typeof patch !== "object" || Array.isArray(patch)) return patch;
        return Object.fromEntries(Object.entries({...base as object, ...patch}).filter(([, item]) => item !== undefined));
      };
      const patch = value as ChartSeriesStyle, style = {...next.style, ...patch};
      for (const field of ["fill", "line", "marker"] as const) if (Object.hasOwn(patch, field))
        Object.assign(style, {[field]: merge(next.style?.[field], patch[field])});
      if (patch.marker && typeof patch.marker === "object" && !Array.isArray(patch.marker))
        for (const field of ["fill", "line"] as const) if (Object.hasOwn(patch.marker, field))
          Object.assign(style.marker!, {[field]: merge(next.style?.marker?.[field], patch.marker[field])});
      next = {...next, style};
      continue;
    }
    if (!fields.has(key)) return rejected(`Unsupported chart series field: ${key}.`);
    if (value === null || value === undefined) next = Object.fromEntries(Object.entries(next).filter(([name]) => name !== key));
    else next = {...next, [key]: value};
  }
  if (Object.hasOwn(command.patch, "chartType") || Object.hasOwn(command.patch, "axisGroup")) {
    const type = chart.type ?? "column";
    if (next.chartType && !getChartSeriesCapabilities(type).compatibleChartTypes.includes(next.chartType)) return rejected("This chart cannot use that series type.");
    if (next.axisGroup !== undefined && next.axisGroup !== "primary" && next.axisGroup !== "secondary") return rejected("Unknown chart axis group.");
    const combination = normalizeChartSeriesCombination(type, {chartType: next.chartType, axisGroup: next.axisGroup});
    const {chartType: _type, axisGroup: _axis, ...rest} = next;
    next = {...rest, ...(combination.chartType ? {chartType: combination.chartType} : {}), ...(combination.axisGroup ? {axisGroup: combination.axisGroup} : {})};
  }
  series[index] = next;
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor, chart: {...chart, series}}}});
}
