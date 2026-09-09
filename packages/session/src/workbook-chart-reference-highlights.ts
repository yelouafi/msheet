import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {ChartRangeReference} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookChartReferenceDraft} from "./workbook-chart-reference-command";
import {getWorkbookChartSeriesReadModel} from "./workbook-chart-series-read-model";
import {resolveWorkbookChartReferenceInput} from "./workbook-chart-reference-input";
import {formatCellRange} from "./conditional-format-ranges";

export interface WorkbookChartReferenceHighlightSource {
  readonly objectId: string;
  readonly draft?: Omit<WorkbookChartReferenceDraft, "objectId" | "newSeries">;
}
export function captureWorkbookChartReferenceHighlightSource(source: WorkbookChartReferenceHighlightSource) {
  if (!source || typeof source.objectId !== "string" || !source.objectId) throw new TypeError("Expected a chart reference owner.");
  if (source.draft && (typeof source.draft.sheetId !== "string" || typeof source.draft.text !== "string"
    || !source.draft.target || !["source", "category", "values", "xValues", "bubbleSizes", "nameCell"].includes(source.draft.target.kind)))
    throw new TypeError("Expected a chart reference draft.");
  if (source.draft && "seriesPosition" in source.draft.target) {
    const target = source.draft.target, position = target.seriesPosition;
    if (!(target.kind === "values" && position === "new") && (typeof position !== "number" || !Number.isSafeInteger(position) || position < 0))
      throw new TypeError("Expected an editor series position.");
  } else if (source.draft && source.draft.target.kind !== "source" && source.draft.target.kind !== "category")
    throw new TypeError("Expected an editor series position.");
  return ownData(source);
}
export function getWorkbookChartReferenceHighlightsReadModel(snapshot: WorkbookSessionSnapshot, source: Immutable<WorkbookChartReferenceHighlightSource>) {
  const workbook = snapshot.workbook, object = workbook.object(source.objectId);
  if (object?.kind !== "chart" || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return ownData({status: "inactive" as const});
  const chart = object.chart ?? {};
  const needsSeries = !source.draft || "seriesPosition" in source.draft.target && typeof source.draft.target.seriesPosition === "number";
  const series = needsSeries ? getWorkbookChartSeriesReadModel(snapshot, source.objectId) : null;
  const ranges: {reference: Immutable<ChartRangeReference>; color: string}[] = [];
  const primary = "#1a73e8", labels = "#9aa0a6";
  const add = (reference: Immutable<ChartRangeReference> | null | undefined, color: string) => {if (reference) ranges.push({reference, color});};
  try {
    if (source.draft) {
      const draft = source.draft, target = draft.target;
      const item = "seriesPosition" in target && typeof target.seriesPosition === "number" ? series?.items[target.seriesPosition] : undefined;
      const parsed = resolveWorkbookChartReferenceInput(workbook, draft.sheetId, draft.text,
        target.kind === "source" ? "source" : target.kind === "nameCell" ? "cell" : "vector");
      if (parsed.ok) add(parsed.reference, target.kind === "category" ? labels : item?.color ?? primary);
    } else {
      const definitions = workbook.chartSeriesDefinitions(source.objectId);
      add(chart.categorySource ?? definitions?.sourceCategorySource, labels);
      for (const item of series?.items ?? []) {
        if (item.nameSource) add({sheetId: item.nameSource.sheetId, range: {start: item.nameSource.cell, end: item.nameSource.cell}}, item.color);
        add(item.valuesSource, item.color); add(item.xValuesSource, item.color); add(item.bubbleSizeSource, item.color);
      }
      // Some source vectors span worksheets and cannot be represented by a
      // single role reference. Retain their exact source areas instead.
      if (!ranges.length || series?.items.some(item => !item.valuesSource)) {
        if (chart.source?.kind === "range") add(chart.source, primary);
        else if (chart.source?.kind === "namedRange") {
          const resolved = workbook.staticNamedReference(object.sheetId, chart.source.name, chart.source.scope);
          if (resolved.status === "resolved") for (const area of resolved.areas) add({sheetId: area.sheetId, range: area.range}, primary);
        } else if (chart.source?.kind === "pivotTableResult") {
          const id = chart.source.pivotTableId;
          const pivot = workbook.pivotReports().find(pivot => pivot.id === id);
          if (pivot?.range) add({sheetId: pivot.sheetId, range: pivot.range}, primary);
        }
      }
    }
    const refs = ranges.flatMap(({reference, color}) => {
      const sheet = workbook.sheets.find(sheet => sheet.id === reference.sheetId && sheet.visibility === "visible");
      if (!sheet) return [];
      return (reference.areas ?? [reference.range]).flatMap(range => {
        if ([range.start, range.end].some(cell => cell.row < 0 || cell.col < 0 || cell.row >= sheet.rows || cell.col >= sheet.columns)) return [];
        return [{start: 0, end: 0, label: formatCellRange(range), color, sheet: sheet.name,
          cells: [{...range.start}, {...range.end}], lineStyle: source.draft ? "dashed" as const : "solid" as const,
          suppressSelectionOverlay: Boolean(source.draft)}];
      });
    });
    return ownData({status: "available" as const, refs});
  } catch {
    return ownData({status: "unavailable" as const});
  }
}
