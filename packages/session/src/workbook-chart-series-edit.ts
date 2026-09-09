import {ownData, type Immutable} from "@msheet/core/owned-data";
import {materializeWorkbookChartSeriesStyles} from "./workbook-chart-series-style";
import type {ChartRangeReference, ChartSeriesSpec} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
type Target = {readonly objectId: string; readonly sheetId: string; readonly expectedRevision: number};
export type WorkbookChartSeriesEditCommand = Target & (
  | {readonly kind: "session.addChartSeries"; readonly source: Immutable<ChartRangeReference>; readonly name?: string; readonly color?: string}
  | {readonly kind: "session.moveChartSeries"; readonly seriesIndex: number; readonly toIndex: number}
  | {readonly kind: "session.removeChartSeries"; readonly seriesIndex: number}
  | {readonly kind: "session.setChartSeriesRange"; readonly seriesIndex: number; readonly role: "values" | "xValues" | "bubbleSizes"; readonly source: Immutable<ChartRangeReference> | null}
  | {readonly kind: "session.setChartSeriesName"; readonly seriesIndex: number; readonly input:
    {readonly kind: "automatic"} | {readonly kind: "text"; readonly text: string} | {readonly kind: "cell"; readonly source: NonNullable<ChartSeriesSpec["nameSource"]>}}
);
function isVector(source: Immutable<ChartRangeReference> | null | undefined): boolean {
  if (!source || typeof source !== "object" || Array.isArray(source)) return false;
  const ranges = source.areas ?? (source.range ? [source.range] : []);
  return Array.isArray(ranges) && ranges.length > 0 && ranges.every(range => range?.start && range.end
    && (range.start.row === range.end.row || range.start.col === range.end.col));
}
export function prepareWorkbookChartSeriesEdit(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookChartSeriesEditCommand) {
  const rejected = (message: string) => ({status: "rejected" as const, code: "invalidChartSeries", message});
  const object = workbook.object(command.objectId);
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId
    || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return rejected("The chart is no longer available on this worksheet.");
  const chart = object.chart ?? {};
  if (chart.pivotChart) return rejected("PivotChart data and series order are managed by their PivotTable.");
  const definitions = workbook.chartSeriesDefinitions(object.id)!;
  let series: Immutable<ChartSeriesSpec>[] = materializeWorkbookChartSeriesStyles(chart, definitions.series);
  let index = "seriesIndex" in command ? command.seriesIndex : -1;
  const bubbleIndex = definitions.implicitBubblePresentationIndex;
  if (bubbleIndex !== null) {
    if (command.kind !== "session.addChartSeries" && index !== bubbleIndex) return rejected("Choose the logical Bubble series.");
    if (command.kind !== "session.setChartSeriesName") {
      const roles = definitions.implicitBubbleRoles;
      if (!roles?.valuesSource || !roles.xValuesSource || !roles.bubbleSizeSource) return rejected("Bubble roles cannot be resolved.");
      const {sourceIndex: _sourceIndex, ...presentation} = series[bubbleIndex];
      series = [{...roles, ...presentation}];
      index = 0;
    }
  }
  if (command.kind !== "session.addChartSeries" && (!Number.isSafeInteger(index) || index < 0 || index >= series.length))
    return rejected("The chart series is no longer available.");
  switch (command.kind) {
    case "session.addChartSeries":
      if (chart.type === "pie") return rejected("Pie charts display one series.");
      if (!isVector(command.source)) return rejected("Series values require one-dimensional ranges.");
      if (command.name !== undefined && typeof command.name !== "string") return rejected("Expected a series name.");
      series.push({valuesSource: command.source, ...(command.name === undefined ? {} : {name: command.name.trim()}),
        ...(command.color === undefined ? {} : {color: command.color})});
      break;
    case "session.moveChartSeries": {
      if (bubbleIndex !== null || !Number.isSafeInteger(command.toIndex) || command.toIndex < 0 || command.toIndex >= series.length)
        return rejected("Choose a valid series destination.");
      const [moved] = series.splice(index, 1); series.splice(command.toIndex, 0, moved); break;
    }
    case "session.removeChartSeries":
      if (series.length <= 1) return rejected("A chart must retain at least one series.");
      series.splice(index, 1); break;
    case "session.setChartSeriesRange": {
      if (!["values", "xValues", "bubbleSizes"].includes(command.role)) return rejected("Unknown chart series role.");
      if (command.source !== null && !isVector(command.source) || command.role === "values" && command.source === null)
        return rejected("Series values require one-dimensional ranges.");
      const key = command.role === "values" ? "valuesSource" : command.role === "xValues" ? "xValuesSource" : "bubbleSizeSource";
      let next = Object.fromEntries(Object.entries(series[index]).filter(([name]) => name !== key));
      if (command.role === "values") next = Object.fromEntries(Object.entries(next).filter(([name]) => name !== "sourceIndex"));
      series[index] = {...next, ...(command.source ? {[key]: command.source} : {})};
      break;
    }
    case "session.setChartSeriesName": {
      const {name: _name, nameSource: _nameSource, ...rest} = series[index];
      const input = command.input;
      if (input?.kind === "automatic") series[index] = rest;
      else if (input?.kind === "text" && typeof input.text === "string") series[index] = {...rest, ...(input.text.trim() ? {name: input.text.trim()} : {})};
      else if (input?.kind === "cell") {
        if (!input.source?.cell || typeof input.source.sheetId !== "string") return rejected("Expected a series name cell.");
        series[index] = {...rest, nameSource: input.source};
      }
      else return rejected("Expected a series name or cell reference.");
      break;
    }
  }
  const {seriesStyles: _styles, ...rest} = chart;
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor, chart: {...rest, series}}}});
}
