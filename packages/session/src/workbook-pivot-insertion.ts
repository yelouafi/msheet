import {pivotNameKey} from "@msheet/core";
import {ownData} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {DEFAULT_NEW_PIVOT_STYLE_OPTIONS} from "@msheet/pivot";
import type {WorkbookPivotSourceInput, WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./workbook-session";
import {resolveWorkbookReferenceInput} from "./workbook-reference-input";
import {recommendWorkbookPivotLayout} from "./workbook-pivot-recommended-layout";
export interface WorkbookInsertPivotCommand {
  readonly kind: "session.insertPivot";
  readonly expectedRevision: number;
  readonly sourceSheetId: string;
  readonly command: Extract<WorkbookCommand, {kind: "pivot.create" | "pivot.createOnNewSheet"}>;
}
export interface WorkbookPivotInsertionDraft {
  readonly name: string;
  /** "recommended": the dialog's default (recommendWorkbookPivotLayout); "automatic": every number in Values, every
   * other field in Rows. */
  readonly initialFieldPlacement: "empty" | "recommended" | "automatic";
  /**
   * The source as typed or picked: a range reference resolved on the source sheet (a sheet-qualified one may name
   * another sheet). Absent, or equal to the captured `sourceLabel`, keeps the source captured when the dialog opened;
   * without a captured source (the dialog opened on a blank cell) it is required.
   */
  readonly source?: string;
  readonly destination: {readonly kind: "newSheet"; readonly name: string}
    | {readonly kind: "existingSheet"; readonly sheetId: string; readonly anchor: string};
}
/** Cheap toolbar availability; source resolution is deferred until opening. */
export function canInsertWorkbookPivot(snapshot: WorkbookSessionSnapshot) {
  return !snapshot.editing && snapshot.selection.ranges.length === 1
    && snapshot.workbook.sheets.some(sheet => sheet.id === snapshot.activeSheetId && sheet.visibility === "visible");
}
/** What a report is created with whatever its source: the revision, names and destinations. */
function deriveDraft(snapshot: WorkbookSessionSnapshot) {
  const workbook = snapshot.workbook;
  const reportNames = new Set(workbook.pivotReports().map(report => pivotNameKey(report.name)));
  let index = 1; while (reportNames.has("PIVOTTABLE" + index)) index++;
  const name = "PivotTable" + index;
  const sheetNames = new Set(workbook.sheets.map(sheet => sheet.name.toUpperCase()));
  if (workbook.settings.workbookName) sheetNames.add(workbook.settings.workbookName.toUpperCase());
  index = 1; while (sheetNames.has("PIVOT " + index)) index++;
  return {expectedRevision: workbook.revision, sourceSheetId: snapshot.activeSheetId, name, newSheetName: "Pivot " + index,
    destinations: workbook.sheets.filter(sheet => sheet.visibility === "visible").map(sheet => ({id: sheet.id, name: sheet.name,
      enabled: !workbook.sheet(sheet.id).protection || workbook.sheet(sheet.id).protection!.permissions.pivotTables}))};
}
/**
 * The source captured from the selection (its table, or the current region around it) with its fields. When the
 * selection gives none, `enabled: false` with the reason and the `draft` that a typed or picked source can still be
 * created with; `draft` is null when nothing can be inserted (editing, several ranges, a hidden sheet).
 */
function derive(snapshot: WorkbookSessionSnapshot) {
  if (!canInsertWorkbookPivot(snapshot)) return ownData({enabled: false as const, code: "invalidSelection", draft: null});
  const draft = deriveDraft(snapshot);
  const reject = (code: string) => ownData({enabled: false as const, code, draft});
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
    return ownData({enabled: true as const, ...draft, source: preview.source, sourceLabel, fields: preview.fields, rowCount: preview.rowCount,
      dataSheetId: preview.sheetId, dataRange: preview.dataRange});
  } catch {return reject("invalidSource");}
}
/** Captures the source once; submission cannot silently switch to a later selection. */
export function createWorkbookPivotInsertion(session: WorkbookSession) {
  const snapshot = session.snapshot(), model = derive(snapshot); let disposed = false;
  return {read: () => model,
    submit: async (draft: WorkbookPivotInsertionDraft) => {
      const rejected = (code = "invalidPivotInsertion") => ({status: "rejected" as const, code, message: "Choose a valid PivotTable source and destination."});
      const base = model.enabled ? model : model.draft;
      if (disposed || !base || !draft || !["empty", "recommended", "automatic"].includes(draft.initialFieldPlacement)
        || draft.source !== undefined && typeof draft.source !== "string") return rejected();
      let source, fields, dataSheetId, dataRange, sourceSheetId = base.sourceSheetId;
      if (model.enabled && (draft.source === undefined || draft.source.trim() === model.sourceLabel)) ({source, fields, dataSheetId, dataRange} = model);
      else {
        // Without a captured source only a typed or picked one can be created.
        if (draft.source === undefined) return rejected("invalidPivotSource");
        const resolved = resolveWorkbookReferenceInput(snapshot.workbook, base.sourceSheetId, draft.source);
        if (resolved.ok && resolved.whole) return rejected("wholeAxisUnsupported");
        const preview = resolved.ok && snapshot.workbook.sheets.some(sheet => sheet.id === resolved.sheetId && sheet.visibility === "visible")
          ? snapshot.workbook.pivotSource({kind: "range", sheetId: resolved.sheetId, range: resolved.range, refreshPolicy: "manual"}) : null;
        if (!resolved.ok || !preview?.ok || !preview.rowCount) return rejected("invalidPivotSource");
        ({source, fields, sheetId: dataSheetId, dataRange} = preview); sourceSheetId = resolved.sheetId;
      }
      const automatic = draft.initialFieldPlacement === "automatic", numeric = fields.filter(field => field.kind === "number");
      const values = automatic ? numeric.length ? numeric : fields.slice(0, 1) : [];
      const layout = draft.initialFieldPlacement === "recommended" ? recommendWorkbookPivotLayout(snapshot.workbook, dataSheetId, dataRange, fields)
        : {rowFieldIds: automatic ? fields.filter(field => field.kind !== "number").map(field => field.id) : [],
          measures: values.map((field, index) => ({id: `measure-${index + 1}`, sourceFieldId: field.id,
            caption: `${field.kind === "number" ? "Sum" : "Count"} of ${field.name}`, summarizeBy: field.kind === "number" ? "sum" as const : "count" as const}))};
      const definition = {...layout, columnFieldIds: [], filters: [], style: {...DEFAULT_NEW_PIVOT_STYLE_OPTIONS}};
      let command: WorkbookInsertPivotCommand["command"];
      if (draft.destination?.kind === "newSheet") command = {kind: "pivot.createOnNewSheet", name: draft.name, sheetName: draft.destination.name, source, definition};
      else if (draft.destination?.kind === "existingSheet") {
        const destination = draft.destination, resolved = resolveWorkbookReferenceInput(snapshot.workbook, destination.sheetId, destination.anchor);
        if (resolved.ok && resolved.whole) return rejected("wholeAxisUnsupported");
        if (!base.destinations.some(sheet => sheet.id === destination.sheetId && sheet.enabled) || !resolved.ok || resolved.sheetId !== destination.sheetId
          || resolved.range.start.row !== resolved.range.end.row || resolved.range.start.col !== resolved.range.end.col) return rejected("invalidPivotDestination");
        command = {kind: "pivot.create", name: draft.name, sheetId: destination.sheetId, anchor: resolved.range.start, source, definition};
      } else return rejected();
      return session.execute({kind: "session.insertPivot", expectedRevision: base.expectedRevision, sourceSheetId, command});
    },
    dispose: () => {disposed = true;},
  };
}
