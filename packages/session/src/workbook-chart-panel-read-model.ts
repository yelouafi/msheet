import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SpreadsheetChartEditorReadModel} from "./sheet-object-session";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookChartEditorReadModel} from "./workbook-chart-editor-read-model";
import {formatWorkbookChartReference} from "./workbook-chart-reference-input";
import {formatCellRange} from "./conditional-format-ranges";

/** Shared panel contract; existing session models are also valid inputs. */
export type WorkbookChartPanelReadModel = Omit<Immutable<SpreadsheetChartEditorReadModel>, "categoryCount" | "seriesCount" | "namedRangeSourceOptions"> & {
  readonly categoryCount: number | null;
  readonly seriesCount: number | null;
  readonly categorySheetId?: string;
  readonly enabled?: boolean;
  readonly canConvertPivotChart?: boolean;
  readonly readErrors?: readonly string[];
  readonly namedRangeSourceOptions: readonly (Immutable<SpreadsheetChartEditorReadModel["namedRangeSourceOptions"][number]> & {readonly sheetNames?: readonly string[]})[];
};
function derive(snapshot: WorkbookSessionSnapshot, objectId: string): WorkbookChartPanelReadModel | null {
  const model = getWorkbookChartEditorReadModel(snapshot, objectId);
  if (!model) return null;
  const {type: _type, ...presentation} = model.presentation;
  const source = model.source.source, category = model.source.categorySource;
  const table = source?.kind === "table" ? model.sources.tables.find(table => table.id === source.tableId) : undefined;
  const pivot = source?.kind === "pivotTableResult" ? model.sources.pivotTables.find(pivot => pivot.id === source.pivotTableId) : undefined;
  const named = source?.kind === "namedRange" ? model.sources.namedRanges.find(name => name.name.toUpperCase() === source.name.toUpperCase()) : undefined;
  const sourceSheetId = source?.kind === "range" ? source.sheetId : table?.sheetId ?? pivot?.sheetId
    ?? (named && named.areas.every(area => area.sheetId === named.areas[0].sheetId) ? named.areas[0].sheetId : model.sheetId);
  const referenceText = (reference: Parameters<typeof formatWorkbookChartReference>[0] | null) => reference ? formatWorkbookChartReference(reference) : "";
  return ownData({activeSheetId: model.sheetId, objectId, enabled: model.enabled, canConvertPivotChart: model.enabled && model.isPivotChart, readErrors: model.readErrors,
    ...presentation, chartType: model.presentation.type, chartTypes: model.chartTypes.map(choice => choice.type),
    customColors: model.customColors, seriesColorPalette: model.seriesColorPalette,
    categoryCount: model.categoryCount, seriesCount: model.seriesCount, categoryItems: model.categories.items.map(({index, name, color}) => ({index, name, color})),
    categoryRange: category?.range ?? null, categoryRangeText: category ? referenceText(category) : "",
    categorySheetId: category?.sheetId ?? sourceSheetId, dataMapping: null, isPivotChart: model.isPivotChart,
    sourceKind: source?.kind ?? null, sourceRange: source?.kind === "range" ? source.range ?? null : null,
    sourceRangeText: source?.kind === "range" ? referenceText(source) : "", sourceOrientation: source?.orientation ?? null,
    sourceSheetId: source ? sourceSheetId : null, sourceIncludeTotals: source?.kind === "table" ? source.includeTotals ?? false : false,
    sourceNamedRangeName: source?.kind === "namedRange" ? source.name : null,
    sourcePivotTableId: source?.kind === "pivotTableResult" ? source.pivotTableId : null,
    sourceTableId: source?.kind === "table" ? source.tableId : null,
    sourceTableColumnIds: source?.kind === "table" ? source.columnIds ?? table?.columns.map(column => column.id) ?? [] : [],
    tableSourceOptions: model.sources.tables.map(({id, name, sheetId, sheetName, columns, showTotals}) => ({id, name, sheetId, sheetName, columns, showTotals})),
    pivotTableSourceOptions: model.sources.pivotTables.map(({id, name, sheetId, sheetName}) => ({id, name, sheetId, sheetName})),
    namedRangeSourceOptions: model.sources.namedRanges.map(name => {
      const sheetId = name.areas.every(area => area.sheetId === name.areas[0].sheetId) ? name.areas[0].sheetId : model.sheetId;
      return {name: name.name, sheetId, sheetName: snapshot.workbook.sheets.find(sheet => sheet.id === sheetId)?.name ?? "",
        sheetNames: [...new Set(name.areas.map(area => snapshot.workbook.sheets.find(sheet => sheet.id === area.sheetId)?.name ?? ""))]};
    }),
    series: model.series.items.map(item => ({index: item.index, name: item.name ?? `Series ${item.index + 1}`, color: item.color,
      allowedAxisGroups: item.allowedAxisGroups, axisGroup: item.axisGroup, compatibleChartTypes: item.compatibleChartTypes,
      chartTypeOverride: item.chartTypeOverride, sourceIndex: item.authored.sourceIndex ?? null,
      nameMode: item.authored.name !== undefined ? "text" as const : item.nameSource ? "cell" as const : "text" as const,
      ...(item.authored.name === undefined ? {} : {nameOverride: item.authored.name}),
      ...(item.target?.kind === "pivot" ? {semanticKey: item.target.semanticKey} : {}),
      ...(item.style ? {style: item.style} : {}),
      nameRangeText: item.nameSource ? formatCellRange({start: item.nameSource.cell, end: item.nameSource.cell}) : "",
      nameSheetId: item.nameSource?.sheetId ?? sourceSheetId, nameSourceOverridden: Boolean(item.authored.nameSource),
      valuesRangeText: referenceText(item.valuesSource), valuesSheetId: item.valuesSource?.sheetId ?? sourceSheetId,
      valuesSourceOverridden: item.authored.sourceIndex === undefined && Boolean(item.authored.valuesSource),
      xValuesRangeText: referenceText(item.xValuesSource), xValuesSheetId: item.xValuesSource?.sheetId ?? sourceSheetId,
      bubbleSizeRangeText: referenceText(item.bubbleSizeSource), bubbleSizeSheetId: item.bubbleSizeSource?.sheetId ?? sourceSheetId,
    }))});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, WorkbookChartPanelReadModel | null>>();
export function getWorkbookChartPanelReadModel(snapshot: WorkbookSessionSnapshot, objectId: string | null = snapshot.selectedSheetObjectId) {
  if (objectId === null) return null;
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId)!;
}
