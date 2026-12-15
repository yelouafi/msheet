import {resolveChartSeriesSource} from "@msheet/workbook-runtime";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import {
  getChartPresentationColor,
  getChartSeriesCapabilities,
  mergeChartSeriesStyles,
  normalizeChartSeriesCombination,
} from "@msheet/charts";
import type {ChartSeriesSpec} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookChartSeriesEditCommand} from "./workbook-chart-series-edit";
import type {WorkbookChartSeriesPresentationCommand} from "./workbook-chart-series-presentation";
import {materializeWorkbookChartSeriesStyles} from "./workbook-chart-series-style";

function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "chart") return null;
  const chart = object.chart ?? {}, chartType = chart.type ?? "column";
  const target = {objectId, sheetId: object.sheetId, expectedRevision: workbook.revision};
  const protection = workbook.sheet(object.sheetId).protection;
  const enabled = !snapshot.editing && workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.editObjects);
  try {
    const definitions = workbook.chartSeriesDefinitions(objectId)!;
    const data = workbook.chartData(objectId, "unfiltered");
    const pivot = definitions.kind === "pivot";
    const ordinary = materializeWorkbookChartSeriesStyles(chart, definitions.series);
    const entries = pivot ? (data?.series ?? []).map((resolved, index) => {
      const presentationIndex = resolved.semanticKey ? definitions.series.findIndex(spec => spec.semanticKey === resolved.semanticKey) : -1;
      const authored = presentationIndex >= 0 ? definitions.series[presentationIndex]
        : definitions.series[resolved.presentationIndex ?? -1] ?? {};
      const spec = {...authored, style: mergeChartSeriesStyles(chart.seriesStyles?.[resolved.presentationIndex ?? resolved.sourceIndex ?? index], authored.style)};
      return {index, spec, authored, resolved,
        color: getChartPresentationColor(resolved.sourceIndex ?? index, resolved.color ?? spec.color, spec.style, chart.style?.palette)};
    }) : ordinary.flatMap((spec, index) => {
      if (definitions.implicitBubblePresentationIndex !== null && index !== definitions.implicitBubblePresentationIndex) return [];
      return [{index, spec, authored: definitions.series[index], color: spec.color,
        resolved: data?.series.find(series => (series.presentationIndex ?? series.sourceIndex) === index)}];
    });
    const items = entries.map(({index, spec, authored, resolved, color}, position) => {
      const source = resolveChartSeriesSource(spec, definitions.sourceSeries, chart.source?.orientation);
      const roles = definitions.implicitBubblePresentationIndex === index ? definitions.implicitBubbleRoles : undefined;
      const combination = normalizeChartSeriesCombination(chartType, {chartType: spec.chartType, axisGroup: spec.axisGroup});
      const capabilities = getChartSeriesCapabilities(chartType, combination.chartType);
      const seriesTarget: WorkbookChartSeriesPresentationCommand["target"] | null = pivot
        ? resolved?.semanticKey ? {kind: "pivot", semanticKey: resolved.semanticKey} : null
        : {kind: "series", index};
      const resetPresentationCommand: WorkbookChartSeriesPresentationCommand | null = enabled && seriesTarget
        ? {...target, kind: "session.patchChartSeriesPresentation", target: seriesTarget, patch: {color: null, style: null, chartType: null, axisGroup: null}} : null;
      const structural = enabled && !pivot;
      const move = (toPosition: number): WorkbookChartSeriesEditCommand | null => structural && toPosition >= 0 && toPosition < entries.length
        ? {...target, kind: "session.moveChartSeries", seriesIndex: index, toIndex: entries[toPosition].index} : null;
      return {index, sourceIndex: resolved?.sourceIndex ?? source?.sourceIndex ?? null, target: enabled ? seriesTarget : null, authored: authored as Immutable<ChartSeriesSpec>,
        name: resolved?.name ?? definitions.seriesNames?.[index] ?? spec.name ?? source?.name ?? null, color, style: spec.style ?? null,
        valuesSource: (chartType === "bubble" ? spec.valuesSource : undefined) ?? roles?.valuesSource
          ?? (spec.sourceIndex !== undefined || spec.sourceLine ? source?.valuesSource : spec.valuesSource) ?? null,
        xValuesSource: spec.xValuesSource ?? roles?.xValuesSource ?? null,
        bubbleSizeSource: spec.bubbleSizeSource ?? roles?.bubbleSizeSource ?? null,
        nameSource: spec.nameSource ?? roles?.nameSource ?? source?.nameSource ?? null,
        axisGroup: combination.axisGroup ?? "primary", chartTypeOverride: combination.chartType ?? null,
        allowedAxisGroups: capabilities.allowedAxisGroups, compatibleChartTypes: capabilities.compatibleChartTypes,
        resetPresentationCommand, moveEarlierCommand: move(position - 1), moveLaterCommand: move(position + 1),
        removeCommand: structural && entries.length > 1
          ? {...target, kind: "session.removeChartSeries" as const, seriesIndex: index} : null};
    });
    return ownData({...target, enabled, canEditSources: enabled && !pivot, canAddSeries: enabled && !pivot && chartType !== "pie",
      items, categoryCount: data?.categories.length ?? 0, readError: null});
  } catch (error) {
    return ownData({...target, enabled: false, canEditSources: false, canAddSeries: false, items: [], categoryCount: null,
      readError: error instanceof Error ? error.message : String(error)});
  }
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
/** Semantic editor entries retain durable indexes and exact references, never visible-point envelopes. */
export function getWorkbookChartSeriesReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId)!;
}
export type WorkbookChartSeriesReadModel = NonNullable<ReturnType<typeof getWorkbookChartSeriesReadModel>>;
