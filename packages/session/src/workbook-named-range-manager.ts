import {normalizeBounds} from "@msheet/core/bounds";
import {SpreadsheetError} from "@msheet/core/errors";
import {getNamedRangeScope} from "@msheet/core/named-ranges";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState} from "@msheet/core/types";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {NamedRangeItemReadModel, NamedRangeListView} from "./named-range-types";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {formatWorkbookReferenceLabel} from "./workbook-reference-pick";
import {formatWorkbookNamedRangeReference} from "./workbook-named-range-reference";

/**
 * The defined-name form of one rectangular selection on `sheetId` (the default "Refers to" of a new name), or "" when
 * that sheet is gone or the selection is not one rectangle.
 */
export function getWorkbookNamedRangeSelectionReference(snapshot: WorkbookSessionSnapshot, sheetId: string, selection: Immutable<SelectionState>) {
  const sheet = snapshot.workbook.sheets.find(candidate => candidate.id === sheetId);
  if (!sheet || selection.ranges.length !== 1) return "";
  const range = selection.ranges[0], bounds = normalizeBounds(range);
  return formatWorkbookReferenceLabel(snapshot.workbook, {mode: "range", style: "absolute", ownerSheetId: sheetId, sheetId,
    start: bounds.topLeft, end: bounds.bottomRight, whole: range.whole});
}

const listKey = (item: NamedRangeItemReadModel, sort: NonNullable<NamedRangeListView["sort"]>) => sort === "scope"
  ? item.scope.kind === "workbook" ? "" : item.scopeSheetName ?? "" : item[sort];

/**
 * Spreadsheet meaning for the manager: every name (`items`: by name, a workbook name before same-spelling worksheet
 * names) and the list `view` asks for (`visibleItems`: filtered, then sorted by one column, ties in `items` order).
 * Drafts stay UI-side.
 */
export function getWorkbookNamedRangeManagerReadModel(snapshot: WorkbookSessionSnapshot, view: NamedRangeListView = {}) {
  const {workbook, activeSheetId, selection} = snapshot, settings = workbook.settings;
  const sheets = workbook.sheets.map(({id, name}) => ({id, name}));
  const byId = new Map(sheets.map(sheet => [sheet.id, sheet]));
  const items: NamedRangeItemReadModel[] = [];
  for (const [id, name] of Object.entries(workbook.namedRanges)) {
    const target = byId.get(name.sheetId), scope = getNamedRangeScope(name);
    let value = "", hasError = Boolean(name.referenceError), valueUnavailable = false;
    try {
      const evaluated = workbook.definedNameValue(id, activeSheetId, selection.activeCell);
      if (evaluated?.kind === "collection" || evaluated?.kind === "function") value = "{...}";
      else if (evaluated?.kind === "scalar") {
        const stored = evaluated.value;
        const scalar = stored && typeof stored === "object" && stored.kind === "error"
          ? new SpreadsheetError(stored.type, stored.message) : stored;
        hasError ||= scalar instanceof SpreadsheetError;
        value = formatCellDisplayValue({input: "", value: scalar}, settings.locale,
          settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage);
      }
    } catch (error) {
      if (!(error instanceof CalculationLimitError)) throw error;
      valueUnavailable = true;
    }
    items.push({id, name: name.name, kind: "definedName", scope,
      editable: !name.source && !snapshot.editing, definitionEditable: !name.source && !snapshot.editing,
      removable: !name.source && !snapshot.editing,
      ...(name.source ? {managedBy: "pivot" as const} : {}),
      ...(scope.kind === "worksheet" ? {scopeSheetName: byId.get(scope.sheetId)?.name} : {}),
      ...(target ? {targetSheetId: target.id, targetSheetName: target.name} : {}),
      reference: name.refersTo ?? (name.referenceError ? `=${name.referenceError}`
        : target ? formatWorkbookNamedRangeReference(target.name, name.start, name.end) : "=#REF!"),
      hasReferenceError: Boolean(name.referenceError) || !target,
      navigable: !snapshot.editing && !name.refersTo && !name.referenceError && Boolean(target),
      comment: name.comment ?? "", value, hasError, valueUnavailable});
  }
  for (const table of Object.values(workbook.tables)) {
    const target = byId.get(table.sheetId);
    if (!target) continue;
    const bounds = normalizeBounds(table.range);
    items.push({id: `table:${table.id}`, name: table.name, kind: "tableName", managedBy: "table",
      editable: !snapshot.editing, definitionEditable: false, removable: false,
      scope: {kind: "workbook"}, targetSheetId: target.id, targetSheetName: target.name,
      reference: formatWorkbookNamedRangeReference(target.name, bounds.topLeft, bounds.bottomRight),
      hasReferenceError: false, navigable: !snapshot.editing, comment: "", value: "{...}", hasError: false, valueUnavailable: false});
  }
  items.sort((a, b) => a.name.localeCompare(b.name, undefined, {sensitivity: "base"})
    || (a.scope.kind === b.scope.kind ? 0 : a.scope.kind === "workbook" ? -1 : 1) || a.id.localeCompare(b.id));
  const {filter = "all", sort = "name", descending = false} = view;
  const visibleItems = items.filter(item => filter === "errors" ? item.hasError : filter === "noErrors" ? !item.hasError
    : filter === "worksheet" || filter === "workbook" ? item.scope.kind === filter
    : filter === "defined" ? item.kind === "definedName" : filter === "tables" ? item.kind === "tableName" : true)
    .sort((left, right) => {
      const compared = listKey(left, sort).localeCompare(listKey(right, sort), undefined, {numeric: true, sensitivity: "base"});
      return descending ? -compared : compared;
    });
  return ownData({revision: workbook.revision, activeSheetId, sheets, items, visibleItems, enabled: !snapshot.editing,
    selectionReference: getWorkbookNamedRangeSelectionReference(snapshot, activeSheetId, selection)});
}
