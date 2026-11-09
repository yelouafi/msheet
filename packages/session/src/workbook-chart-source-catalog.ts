import {classifyWorkbookReferenceArea} from "./workbook-reference-input";
import {ownData} from "@msheet/core/owned-data";
import {getNamedRangeStorageKey, getVisibleNamedRanges} from "@msheet/core/named-ranges";
import type {ChartDataSource} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookChartSourceReadModel, type WorkbookChartSourceCommand} from "./workbook-chart-source";

function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const model = getWorkbookChartSourceReadModel(snapshot, objectId);
  if (!model) return null;
  const workbook = snapshot.workbook, sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]));
  const orientation = model.source?.orientation ?? "columns";
  const command = (source: ChartDataSource): WorkbookChartSourceCommand | null => model.enabled
    ? {kind: "session.setChartSource", objectId, sheetId: model.sheetId, expectedRevision: model.expectedRevision, source} : null;
  const byName = (left: {name: string}, right: {name: string}) => left.name.localeCompare(right.name);
  const tables = Object.values(workbook.tables).flatMap(table => {
    const sheet = sheets.get(table.sheetId);
    if (!sheet) return [];
    return [{id: table.id, name: table.name, sheetId: sheet.id, sheetName: sheet.name,
      columns: [...table.columns].sort((left, right) => left.index - right.index).map(column => ({id: column.id, name: column.name})),
      showTotals: table.showTotals ?? false,
      selectCommand: command({kind: "table", tableId: table.id, orientation})}];
  }).sort(byName);
  const errors: {kind: "namedRange" | "pivotTableResult"; name: string | null; message: string}[] = [];
  const selectedSource = model.source?.kind === "namedRange" ? model.source : null;
  const selectedName = selectedSource?.scope ? workbook.namedRanges[getNamedRangeStorageKey(selectedSource.name, selectedSource.scope)] : undefined;
  const visibleNames = getVisibleNamedRanges(workbook.namedRanges, model.sheetId);
  const choices = selectedName ? [...visibleNames.filter(name => name.name.toUpperCase() !== selectedName.name.toUpperCase()), selectedName] : visibleNames;
  const namedRanges = choices.flatMap(name => {
    try {
      const scope = name === selectedName ? selectedSource!.scope : undefined;
      const resolved = workbook.staticNamedReference(model.sheetId, name.name, scope);
      if (resolved.status !== "resolved" || !resolved.areas.length) return [];
      const whole = resolved.areas.some(area => {
        const result = classifyWorkbookReferenceArea(area.sheetId, area.range);
        return result.ok && result.whole;
      });
      return [{unavailableReason: whole ? "wholeAxisUnsupported" as const : null, name: name.name, scope: name.scope ?? {kind: "workbook" as const}, areas: resolved.areas,
        selectCommand: whole ? null : command({kind: "namedRange", name: name.name, orientation, ...(scope ? {scope} : {})})}];
    } catch (error) {
      errors.push({kind: "namedRange", name: name.name, message: error instanceof Error ? error.message : String(error)});
      return [];
    }
  }).sort(byName);
  const pivotTables = (() => {
    try {
      return workbook.pivotReports().flatMap(pivot => {
        const sheet = sheets.get(pivot.sheetId);
        if (!sheet || !pivot.range) return [];
        return [{...pivot, range: pivot.range, sheetName: sheet.name,
          selectCommand: command({kind: "pivotTableResult", pivotTableId: pivot.id, orientation})}];
      }).sort(byName);
    } catch (error) {
      errors.push({kind: "pivotTableResult", name: null, message: error instanceof Error ? error.message : String(error)});
      return [];
    }
  })();
  return ownData({objectId, sheetId: model.sheetId, expectedRevision: model.expectedRevision, enabled: model.enabled,
    tables, namedRanges, pivotTables, errors});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
/** Source choices resolve in the chart owner's name scope, independently of grid navigation. */
export function getWorkbookChartSourceCatalogReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId)!;
}
export type WorkbookChartSourceCatalogReadModel = NonNullable<ReturnType<typeof getWorkbookChartSourceCatalogReadModel>>;
