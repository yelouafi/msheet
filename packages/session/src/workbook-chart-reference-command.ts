import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookChartSeriesEditCommand} from "./workbook-chart-series-edit";
import type {WorkbookChartSourceCommand} from "./workbook-chart-source";
import {getWorkbookChartSeriesReadModel} from "./workbook-chart-series-read-model";
import {getWorkbookChartSourceReadModel} from "./workbook-chart-source";
import {resolveWorkbookChartReferenceInput} from "./workbook-chart-reference-input";

export type WorkbookChartEditorReferenceTarget = {readonly kind: "source" | "category"}
  | {readonly kind: "values"; readonly seriesPosition: number | "new"}
  | {readonly kind: "xValues" | "bubbleSizes" | "nameCell"; readonly seriesPosition: number};
export interface WorkbookChartReferenceDraft {
  readonly objectId: string;
  /** Worksheet identity paired with the input; qualifiers may override it. */
  readonly sheetId: string;
  readonly text: string;
  readonly target: WorkbookChartEditorReferenceTarget;
  readonly newSeries?: {readonly name?: string; readonly color?: string};
}
export type WorkbookChartReferenceCommandResult =
  | {readonly ok: true; readonly command: WorkbookChartSourceCommand | WorkbookChartSeriesEditCommand}
  | {readonly ok: false; readonly code: string};

/** Resolve a panel draft against the model's version, including logical Bubble indexes. */
export function prepareWorkbookChartReferenceCommand(snapshot: WorkbookSessionSnapshot, draft: WorkbookChartReferenceDraft): WorkbookChartReferenceCommandResult {
  const unavailable = (): WorkbookChartReferenceCommandResult => ({ok: false, code: "unavailable"});
  const source = getWorkbookChartSourceReadModel(snapshot, draft.objectId);
  if (!source?.enabled || typeof draft.text !== "string") return unavailable();
  const target = {objectId: draft.objectId, sheetId: source.sheetId, expectedRevision: source.expectedRevision};
  const ready = (command: WorkbookChartSourceCommand | WorkbookChartSeriesEditCommand): WorkbookChartReferenceCommandResult => ownData({ok: true, command});
  const kind = draft.target?.kind;
  if (!["source", "category", "values", "xValues", "bubbleSizes", "nameCell"].includes(kind)) return unavailable();
  const text = draft.text.trim();
  if (kind === "category" && !text) return ready({...target, kind: "session.setChartCategorySource", source: null});
  let seriesIndex: number | undefined;
  if ("seriesPosition" in draft.target) {
    const series = getWorkbookChartSeriesReadModel(snapshot, draft.objectId);
    if (!series?.canEditSources) return unavailable();
    const position = draft.target.seriesPosition;
    if (position === "new") {
      if (kind !== "values" || !series.canAddSeries) return unavailable();
    } else {
      if (!Number.isSafeInteger(position) || position < 0 || !series.items[position]) return unavailable();
      seriesIndex = series.items[position].index;
    }
  } else if (kind !== "source" && kind !== "category") return unavailable();
  if ((kind === "xValues" || kind === "bubbleSizes"
    || kind === "values" && seriesIndex !== undefined && snapshot.workbook.object(draft.objectId)?.chart?.type === "bubble") && !text)
    return ready({...target, kind: "session.setChartSeriesRange", seriesIndex: seriesIndex!, role: kind, source: null});
  const parsed = resolveWorkbookChartReferenceInput(snapshot.workbook, draft.sheetId, text,
    kind === "source" ? "source" : kind === "nameCell" ? "cell" : "vector");
  if (!parsed.ok) return parsed;
  const reference = parsed.reference;
  if (kind === "source") {
    const first = (reference.areas ?? [reference.range])[0];
    const orientation = source.source?.orientation ?? (first.end.row - first.start.row >= first.end.col - first.start.col ? "columns" : "rows");
    return ready({...target, kind: "session.setChartSource", source: {kind: "range", ...reference, orientation}});
  }
  if (kind === "category") return ready({...target, kind: "session.setChartCategorySource", source: reference});
  if (kind === "values" && "seriesPosition" in draft.target && draft.target.seriesPosition === "new")
    return ready({...target, kind: "session.addChartSeries", source: reference,
      ...(draft.newSeries?.name === undefined ? {} : {name: draft.newSeries.name}),
      ...(draft.newSeries?.color === undefined ? {} : {color: draft.newSeries.color})});
  if (kind === "nameCell") {
    const range = (reference.areas ?? [reference.range])[0];
    return ready({...target, kind: "session.setChartSeriesName", seriesIndex: seriesIndex!, input: {kind: "cell", source: {sheetId: reference.sheetId, cell: range.start}}});
  }
  return ready({...target, kind: "session.setChartSeriesRange", seriesIndex: seriesIndex!, role: kind as "values" | "xValues" | "bubbleSizes", source: reference});
}
