import { MAX_SHEET_COUNT } from "@msheet/core/cell-address";
import { prepareSheetCopyIdentities, type SheetCopyIdentityCatalog, type SheetCopyIdentityKind } from "./features/sheet-copy-identities";
import type { Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";

/** Root composition inventories authored and retained owners without exposing the
 * aggregate to identity allocation. Only sources used by copied reports and tied
 * to the copied sheet/table are duplicated; external sources remain shared. */
export function prepareWorkbookSheetCopyIdentities(state: Immutable<WorkbookState>, sheetId: string, budget: CalculationBudget) {
  const document = state.document;
  if (Object.keys(document.sheets).length >= MAX_SHEET_COUNT) throw new TypeError("Worksheet catalog capacity exhausted.");
  if (!Object.hasOwn(document.sheets, sheetId)) throw new TypeError("Missing sheet copy source.");
  const empty = () => ({sheets: new Set<string>(), tables: new Set<string>(), columns: new Set<string>(), rules: new Set<string>(),
    objects: new Set<string>(), outlines: new Set<string>(), pivots: new Set<string>(), pivotSources: new Set<string>(), pivotFields: new Set<string>()});
  const copied = empty(), occupied = empty();
  const add = (kind: SheetCopyIdentityKind, id: string, copy = false) => {
    budget.charge("maxExpressionSteps", 1 + id.length);
    if (!occupied[kind].has(id)) {budget.charge("maxMaterializedCells", 1); occupied[kind].add(id);}
    if (copy && !copied[kind].has(id)) {budget.charge("maxMaterializedCells", 1); copied[kind].add(id);}
  };
  for (const sheet of Object.values(document.sheets)) {
    const copy = sheet.id === sheetId;
    add("sheets", sheet.id, copy);
    for (const rules of [sheet.conditionalFormats, sheet.dataValidationRules]) for (const rule of rules ?? []) add("rules", rule.id, copy);
    for (const groups of [sheet.rowGroups, sheet.columnGroups]) for (const group of groups ?? []) add("outlines", group.id, copy);
  }
  for (const table of Object.values(document.tables)) {
    const copy = table.sheetId === sheetId;
    add("tables", table.id, copy);
    for (const column of table.columns) add("columns", column.id, copy);
  }
  for (const object of Object.values(document.sheetObjects)) add("objects", object.id, object.sheetId === sheetId);
  const followingSources = new Set<string>();
  for (const pivot of Object.values(document.pivotTables)) {
    const copy = pivot.sheetId === sheetId;
    add("pivots", pivot.id, copy);
    if (!copy) continue;
    const source = document.pivotSources[pivot.sourceId];
    if (!source) throw new TypeError("Missing copied Pivot source.");
    if (source.kind === "table" ? copied.tables.has(source.tableId) : source.sheetId === sheetId) {
      budget.charge("maxMaterializedCells", 1); followingSources.add(source.id);
    }
  }
  // A control on another sheet cannot control two independent sources. Include
  // its copy when a connected report and its source both follow the new sheet.
  for (const object of Object.values(document.sheetObjects)) {
    budget.charge("maxCellReads", 1);
    if (object.kind !== "slicer" || object.sheetId === sheetId || !followingSources.has(object.slicer.sourceId)) continue;
    budget.charge("maxDependencyEdges", object.slicer.pivotTableIds.length);
    if (object.slicer.pivotTableIds.some(id => copied.pivots.has(id))) add("objects", object.id, true);
  }
  const source = (value: Immutable<CalculatedPivot>["sourceSnapshot"]["source"]) => {
    const copy = followingSources.has(value.id);
    add("pivotSources", value.id, copy);
    if (value.kind === "table") add("tables", value.tableId);
    else {
      add("sheets", value.sheetId);
      if (value.kind === "range") for (const id of value.fieldIds) add("pivotFields", id, copy);
      else for (const field of value.fields) add("pivotFields", field.id, copy);
    }
  };
  for (const value of Object.values(document.pivotSources)) source(value);
  for (const result of Object.values(state.calculation.pivots)) {
    const capture = result.sourceSnapshot, copy = followingSources.has(capture.source.id);
    source(capture.source); add("sheets", capture.sheetId);
    for (const field of capture.fields) {
      // Retained table captures may include removed columns. Reserve those IDs
      // and give copied captures independent identities as well.
      add("columns", field.id, copy && capture.source.kind === "table");
      add("pivotFields", field.id, copy && capture.source.kind !== "table");
    }
  }
  const arrays = (sets: ReturnType<typeof empty>): SheetCopyIdentityCatalog => {
    const result = {} as Record<SheetCopyIdentityKind, string[]>;
    for (const kind of Object.keys(sets) as SheetCopyIdentityKind[]) {
      budget.charge("maxMaterializedCells", sets[kind].size);
      result[kind] = [...sets[kind]];
    }
    return result;
  };
  return prepareSheetCopyIdentities(state.identities, arrays(copied), arrays(occupied), budget);
}
