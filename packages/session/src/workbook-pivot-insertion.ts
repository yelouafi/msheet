import {ownData} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {DEFAULT_NEW_PIVOT_STYLE_OPTIONS} from "@msheet/pivot";
import type {WorkbookPivotSourceInput, WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./workbook-session";
import {resolveWorkbookReferenceInput} from "./workbook-reference-input";
export interface WorkbookInsertPivotCommand {
  readonly kind: "session.insertPivot";
  readonly expectedRevision: number;
  readonly sourceSheetId: string;
  readonly command: Extract<WorkbookCommand, {kind: "pivot.create" | "pivot.createOnNewSheet"}>;
}
export interface WorkbookPivotInsertionDraft {
  readonly name: string;
  readonly initialFieldPlacement: "empty" | "automatic";
  readonly destination: {readonly kind: "newSheet"; readonly name: string}
    | {readonly kind: "existingSheet"; readonly sheetId: string; readonly anchor: string};
}
/** Cheap toolbar availability; source resolution is deferred until opening. */
export function canInsertWorkbookPivot(snapshot: WorkbookSessionSnapshot) {
  return !snapshot.editing && snapshot.selection.ranges.length === 1
    && snapshot.workbook.sheets.some(sheet => sheet.id === snapshot.activeSheetId && sheet.visibility === "visible");
}
function derive(snapshot: WorkbookSessionSnapshot) {
  const reject = (code: string) => ownData({enabled: false as const, code});
  if (!canInsertWorkbookPivot(snapshot)) return reject("invalidSelection");
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, cell = snapshot.selection.activeCell;
  try {
    const table = Object.values(workbook.tables).find(table => table.sheetId === sheetId
      && cell.row >= table.range.start.row && cell.row <= table.range.end.row && cell.col >= table.range.start.col && cell.col <= table.range.end.col);
    let source: WorkbookPivotSourceInput, sourceLabel: string;
    if (table) {source = {kind: "table", tableId: table.id, refreshPolicy: "manual"}; sourceLabel = table.name;}
    else {
      let bounds = normalizeBounds(snapshot.selection.ranges[0]);
      if (bounds.topLeft.row === bounds.bottomRight.row && bounds.topLeft.col === bounds.bottomRight.col) {
        const region = workbook.currentRegion(sheetId, cell);
        if (!region) return reject("emptySource");
        bounds = normalizeBounds(region);
      }
      const range = {start: bounds.topLeft, end: bounds.bottomRight};
      source = {kind: "range", sheetId, range, refreshPolicy: "manual"};
      const name = workbook.sheets.find(sheet => sheet.id === sheetId)!.name;
      sourceLabel = `'${name.replaceAll("'", "''")}'!${coordToLabel(range.start)}:${coordToLabel(range.end)}`;
    }
    const preview = workbook.pivotSource(source);
    if (!preview.ok) return reject(preview.code);
    if (!preview.rowCount) return reject("emptySource");
    const reportNames = new Set(workbook.pivotReports().map(report => report.name.toUpperCase()));
    let index = 1; while (reportNames.has(`PIVOTTABLE ${index}`)) index++;
    const name = `PivotTable ${index}`;
    const sheetNames = new Set(workbook.sheets.map(sheet => sheet.name.toUpperCase()));
    if (workbook.settings.workbookName) sheetNames.add(workbook.settings.workbookName.toUpperCase());
    index = 1; while (sheetNames.has(`PIVOT ${index}`)) index++;
    return ownData({enabled: true as const, expectedRevision: workbook.revision, sourceSheetId: sheetId,
      source: preview.source, sourceLabel, fields: preview.fields, rowCount: preview.rowCount, name, newSheetName: `Pivot ${index}`,
      destinations: workbook.sheets.filter(sheet => sheet.visibility === "visible").map(sheet => ({id: sheet.id, name: sheet.name,
        enabled: !workbook.sheet(sheet.id).protection || workbook.sheet(sheet.id).protection!.permissions.pivotTables})),
    });
  } catch {return reject("invalidSource");}
}
/** Captures the source once; submission cannot silently switch to a later selection. */
export function createWorkbookPivotInsertion(session: WorkbookSession) {
  const snapshot = session.snapshot(), model = derive(snapshot); let disposed = false;
  return {read: () => model,
    submit: async (draft: WorkbookPivotInsertionDraft) => {
      const rejected = (code = "invalidPivotInsertion") => ({status: "rejected" as const, code, message: "Choose a valid PivotTable source and destination."});
      if (disposed || !model.enabled || !draft || !["empty", "automatic"].includes(draft.initialFieldPlacement)) return rejected();
      const automatic = draft.initialFieldPlacement === "automatic", numeric = model.fields.filter(field => field.kind === "number");
      const values = automatic ? numeric.length ? numeric : model.fields.slice(0, 1) : [];
      const definition = {rowFieldIds: automatic ? model.fields.filter(field => field.kind !== "number").map(field => field.id) : [],
        columnFieldIds: [], filters: [], style: {...DEFAULT_NEW_PIVOT_STYLE_OPTIONS},
        measures: values.map((field, index) => ({id: `measure-${index + 1}`, sourceFieldId: field.id,
          caption: `${field.kind === "number" ? "Sum" : "Count"} of ${field.name}`, summarizeBy: field.kind === "number" ? "sum" as const : "count" as const}))};
      let command: WorkbookInsertPivotCommand["command"];
      if (draft.destination?.kind === "newSheet") command = {kind: "pivot.createOnNewSheet", name: draft.name, sheetName: draft.destination.name, source: model.source, definition};
      else if (draft.destination?.kind === "existingSheet") {
        const destination = draft.destination, resolved = resolveWorkbookReferenceInput(snapshot.workbook, destination.sheetId, destination.anchor);
        if (!model.destinations.some(sheet => sheet.id === destination.sheetId && sheet.enabled) || !resolved.ok || resolved.sheetId !== destination.sheetId
          || resolved.range.start.row !== resolved.range.end.row || resolved.range.start.col !== resolved.range.end.col) return rejected("invalidPivotDestination");
        command = {kind: "pivot.create", name: draft.name, sheetId: destination.sheetId, anchor: resolved.range.start, source: model.source, definition};
      } else return rejected();
      return session.execute({kind: "session.insertPivot", expectedRevision: model.expectedRevision, sourceSheetId: model.sourceSheetId, command});
    },
    dispose: () => {disposed = true;},
  };
}
