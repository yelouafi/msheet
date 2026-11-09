import {coordToLabel} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
import {resolveWorkbookReferenceInput} from "./workbook-reference-input";
export type WorkbookPivotSourceEdit = {readonly kind: "range"; readonly sheetId: string; readonly range: string}
  | {readonly kind: "refreshPolicy"; readonly automatic: boolean};
export function readWorkbookPivotSourceSettings(snapshot: WorkbookSessionSnapshot, data: WorkbookPivotEditorData, enabled: boolean) {
  const source = data.source, table = source.kind === "table" ? snapshot.workbook.tables[source.tableId] : null;
  const sheetId = source.kind === "table" ? table?.sheetId ?? data.report.sheetId : source.sheetId;
  const range = source.kind === "table" ? table?.range : source.kind === "range" ? source.range : source.dataRange;
  const reports = snapshot.workbook.pivotReports().filter(report => report.sourceId === source.id).map(report => ({id: report.id, name: report.name, label: `${snapshot.workbook.sheets.find(sheet => sheet.id === report.sheetId)!.name}!${report.name}`, sheetId: report.sheetId}));
  const editable = enabled && reports.every(report => {
    const protection = snapshot.workbook.sheet(report.sheetId).protection;
    return !protection || protection.permissions.pivotTables;
  });
  const target = editable ? {kind: "session.editPivotSource" as const, pivotId: data.report.id, sheetId: data.report.sheetId, expectedRevision: snapshot.workbook.revision} : null;
  return ownData({target, sheetId, range: range ? `${coordToLabel(range.start)}:${coordToLabel(range.end)}` : "", reports,
    sheets: snapshot.workbook.sheets.filter(sheet => sheet.visibility === "visible").map(sheet => ({id: sheet.id, name: sheet.name})),
    automatic: source.refreshPolicy === "onSourceChange",
    refreshCommand: target ? {...target, edit: {kind: "refreshPolicy" as const, automatic: source.refreshPolicy !== "onSourceChange"}} : null});
}
export function prepareWorkbookPivotSourceEdit(snapshot: WorkbookSessionSnapshot, data: WorkbookPivotEditorData, edit: WorkbookPivotSourceEdit) {
  const reject = () => ({status: "rejected" as const, code: "invalidPivotSource", message: "Choose a compatible source range with matching field names."});
  const {id: sourceId, revision: _revision, ...source} = data.source;
  if (!edit) return reject();
  if (edit.kind === "refreshPolicy") {
    if (typeof edit.automatic !== "boolean") return reject();
    return {status: "prepared" as const, source: ownData({...source, refreshPolicy: edit.automatic ? "onSourceChange" as const : "manual" as const})};
  }
  if (edit.kind !== "range" || !snapshot.workbook.sheets.some(sheet => sheet.id === edit.sheetId && sheet.visibility === "visible")) return reject();
  const resolved = resolveWorkbookReferenceInput(snapshot.workbook, edit.sheetId, edit.range);
  if (!resolved.ok || resolved.sheetId !== edit.sheetId) return reject();
  if (resolved.whole) return {status: "rejected" as const, code: "wholeAxisUnsupported", message: "Entire rows or columns are not supported here yet."};
  const table = source.kind === "table" ? snapshot.workbook.tables[source.tableId] : null;
  const oldSheetId = source.kind === "table" ? table?.sheetId : source.sheetId;
  const oldRange = source.kind === "range" ? source.range : source.kind === "table" ? table?.range : source.dataRange;
  if (oldSheetId === resolved.sheetId && oldRange && oldRange.start.row === resolved.range.start.row && oldRange.start.col === resolved.range.start.col
    && oldRange.end.row === resolved.range.end.row && oldRange.end.col === resolved.range.end.col) return {status: "prepared" as const, source};
  const preview = snapshot.workbook.pivotSource({kind: "range", sheetId: edit.sheetId, range: resolved.range, refreshPolicy: source.refreshPolicy});
  if (!preview.ok || !preview.rowCount) return reject();
  const current = snapshot.workbook.pivotSource(source);
  const fields = current.ok ? current.fields : data.retained?.sourceFields ?? [];
  const byName = new Map(fields.map(field => [field.name, field.id]));
  const reserved = new Set(fields.map(field => field.id));
  for (const report of snapshot.workbook.pivotReports()) if (report.sourceId === sourceId) {
    for (const field of snapshot.workbook.pivotEditor(report.id)?.retained?.sourceFields ?? []) reserved.add(field.id);
  }
  const assigned = new Set<string>(); let counter = 1;
  const fieldIds = preview.fields.map(field => {
    let id = byName.get(field.name);
    if (!id || assigned.has(id)) {
      while (reserved.has(`${sourceId}:field:${counter}`) || assigned.has(`${sourceId}:field:${counter}`)) counter++;
      id = `${sourceId}:field:${counter++}`;
    }
    assigned.add(id); return id;
  });
  return {status: "prepared" as const, source: ownData({...preview.source, fieldIds})};
}
