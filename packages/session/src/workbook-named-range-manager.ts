import {normalizeBounds} from "@msheet/core/bounds";
import {colToLetter} from "@msheet/core/cell-address";
import {SpreadsheetError} from "@msheet/core/errors";
import {getNamedRangeScope} from "@msheet/core/named-ranges";
import {ownData} from "@msheet/core/owned-data";
import type {CellCoord} from "@msheet/core/types";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {SpreadsheetNamedRangeItemReadModel} from "./named-range-session";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export function formatWorkbookNamedRangeReference(sheet: string, start: Readonly<CellCoord>, end: Readonly<CellCoord>) {
  const label = (cell: Readonly<CellCoord>) => `$${colToLetter(cell.col)}$${cell.row + 1}`;
  const first = label(start), last = label(end);
  return `='${sheet.replace(/'/g, "''")}'!${first}${first === last ? "" : `:${last}`}`;
}

/** Spreadsheet meaning for the manager; drafts, sorting and filtering stay UI-side. */
export function getWorkbookNamedRangeManagerReadModel(snapshot: WorkbookSessionSnapshot) {
  const {workbook, activeSheetId, selection} = snapshot, settings = workbook.settings;
  const sheets = workbook.sheets.map(({id, name}) => ({id, name}));
  const byId = new Map(sheets.map(sheet => [sheet.id, sheet]));
  const items: (SpreadsheetNamedRangeItemReadModel & {valueUnavailable: boolean})[] = [];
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
  const active = byId.get(activeSheetId), range = selection.ranges.length === 1 ? selection.ranges[0] : undefined;
  const bounds = range ? normalizeBounds(range) : undefined;
  return ownData({revision: workbook.revision, activeSheetId, sheets, items, enabled: !snapshot.editing,
    selectionReference: active && bounds ? formatWorkbookNamedRangeReference(active.name, bounds.topLeft, bounds.bottomRight) : ""});
}
