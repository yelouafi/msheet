import {ownData, type Immutable} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import type {SelectionRange} from "@msheet/core/types";
import type {ChartDataSource, ChartRangeReference, ChartSheetObjectSpec} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

import {classifyWorkbookReferenceArea} from "./workbook-reference-input";

type Target = {readonly objectId: string; readonly sheetId: string; readonly expectedRevision: number};
export type WorkbookChartSourceCommand = Target & (
  | {readonly kind: "session.setChartSource"; readonly source: Immutable<ChartDataSource> | null}
  | {readonly kind: "session.setChartSourceRange"; readonly range: Immutable<SelectionRange>; readonly sourceSheetId?: string}
  | {readonly kind: "session.setChartSourceOrientation"; readonly orientation: "rows" | "columns"}
  | {readonly kind: "session.setChartCategorySource"; readonly source: Immutable<ChartRangeReference> | null}
);

/** Authored source membership is independent of rendering and chart-data reads. */
function deriveSourceReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "chart") return null;
  const sheet = workbook.sheets.find(sheet => sheet.id === object.sheetId);
  const protection = workbook.sheet(object.sheetId).protection;
  return ownData({objectId, sheetId: object.sheetId, expectedRevision: workbook.revision,
    enabled: !snapshot.editing && sheet?.visibility === "visible" && !object.chart?.pivotChart
      && (!protection || protection.permissions.editObjects),
    source: object.chart?.source ?? null, categorySource: object.chart?.categorySource ?? null});
}

const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof deriveSourceReadModel>>>();
export function getWorkbookChartSourceReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot);
  if (!models) { models = new Map(); cache.set(snapshot, models); }
  if (!models.has(objectId)) models.set(objectId, deriveSourceReadModel(snapshot, objectId));
  return models.get(objectId)!;
}
export type WorkbookChartSourceReadModel = NonNullable<ReturnType<typeof getWorkbookChartSourceReadModel>>;

export function prepareWorkbookChartSource(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookChartSourceCommand) {
  const rejected = (message: string) => ({status: "rejected" as const, code: "invalidChartSource", message});
  const object = workbook.object(command.objectId);
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId
    || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return rejected("The chart is no longer available on this worksheet.");
  if (object.chart?.pivotChart) return rejected("PivotChart sources are managed by their PivotTable.");
  let chart: Immutable<ChartSheetObjectSpec> = object.chart ?? {};
  const replaceSource = (source: Immutable<ChartDataSource> | null) => {
    const {source: _source, categorySource: _category, series: _series, seriesStyles: _seriesStyles, ...presentation} = chart;
    // The runtime retires category styles that no longer style a category of the new source.
    chart = {...presentation, ...(source ? {source} : {})};
  };
  switch (command.kind) {
    case "session.setChartSource":
      if (command.source !== null && (!command.source || typeof command.source !== "object" || Array.isArray(command.source)))
        return rejected("Expected a chart source or an explicit reset.");
      if (command.source?.kind === "namedRange") {
        const named = workbook.staticNamedReference(object.sheetId, command.source.name, command.source.scope);
        if (named.status === "resolved" && named.areas.some(area => {
          const reference = classifyWorkbookReferenceArea(area.sheetId, area.range);
          return reference.ok && reference.whole;
        })) return {status: "rejected" as const, code: "wholeAxisUnsupported", message: "Entire rows or columns are not supported here yet."};
      }
      replaceSource(command.source); break;
    case "session.setChartSourceRange": {
      if (!command.range?.start || !command.range.end
        || ![command.range.start.row, command.range.start.col, command.range.end.row, command.range.end.col].every(value => Number.isSafeInteger(value) && value >= 0))
        return rejected("Expected a valid chart source range.");
      const previous = chart.source?.kind === "range" ? chart.source : null;
      const bounds = normalizeBounds(command.range);
      const orientation = previous?.orientation ?? (bounds.bottomRight.row - bounds.topLeft.row >= bounds.bottomRight.col - bounds.topLeft.col ? "columns" : "rows");
      replaceSource({kind: "range", sheetId: command.sourceSheetId ?? previous?.sheetId ?? object.sheetId,
        range: {start: bounds.topLeft, end: bounds.bottomRight}, orientation});
      break;
    }
    case "session.setChartSourceOrientation":
      if (!chart.source) return rejected("Choose chart data before changing its orientation.");
      if (command.orientation !== chart.source.orientation) replaceSource({...chart.source, orientation: command.orientation});
      break;
    case "session.setChartCategorySource": {
      const source = command.source;
      if (source !== null && (!source || typeof source !== "object" || Array.isArray(source)))
        return rejected("Expected category ranges or an explicit reset.");
      if (source?.areas !== undefined && !Array.isArray(source.areas)) return rejected("Expected category range areas.");
      // Labels are a vector. Split membership remains explicit and each area
      // must be one-dimensional; never substitute a bounding rectangle.
      if (source && (source.areas ?? [source.range]).some(range => !range?.start || !range.end
        || range.start.row !== range.end.row && range.start.col !== range.end.col))
        return rejected("Category labels require one-dimensional chart ranges.");
      const {categorySource: _category, ...rest} = chart;
      chart = {...rest, ...(source ? {categorySource: source} : {})};
      break;
    }
  }
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor, chart}}});
}
