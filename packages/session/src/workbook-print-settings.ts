import {ownData, type Immutable} from "@msheet/core/owned-data";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {normalizeBounds} from "@msheet/core/bounds";
import type {WorksheetPrintSettings} from "@msheet/core/types";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {SpreadsheetPrintCommand} from "./print-read-model";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookPrintSettingsIntent = Exclude<SpreadsheetPrintCommand, {kind: "setPrintScope"}>;
export interface WorkbookPrintSettingsCommand {
  readonly kind: "session.editPrintSettings";
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly selection: WorkbookSessionSnapshot["selection"];
  readonly intent: Immutable<WorkbookPrintSettingsIntent>;
}

/** Capture selection meaning before a host dispatches or queues a print control. */
export function createWorkbookPrintSettingsCommand(snapshot: WorkbookSessionSnapshot, intent: Immutable<WorkbookPrintSettingsIntent>): WorkbookPrintSettingsCommand {
  return ownData({kind: "session.editPrintSettings", sheetId: snapshot.activeSheetId,
    expectedRevision: snapshot.workbook.revision, selection: snapshot.selection, intent});
}

export function getWorkbookPrintSettings(snapshot: WorkbookSessionSnapshot, sheetId = snapshot.activeSheetId): Immutable<WorksheetPrintSettings> {
  return snapshot.workbook.sheet(sheetId).printSettings ?? ownData(DEFAULT_WORKSHEET_PRINT_SETTINGS);
}

export function prepareWorkbookPrintSettings(snapshot: WorkbookSessionSnapshot, command: WorkbookPrintSettingsCommand) {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  if (command.expectedRevision !== snapshot.workbook.revision) return reject("staleRevision", "The workbook changed before the print settings were applied.");
  if (snapshot.editing) return reject("editing", "Finish editing before changing print settings.");
  if (command.sheetId !== snapshot.activeSheetId || JSON.stringify(command.selection) !== JSON.stringify(snapshot.selection))
    return reject("selectionChanged", "The print selection changed.");
  const sheet = snapshot.workbook.sheet(command.sheetId);
  if (sheet.protection) return reject("worksheetProtected", "Remove worksheet protection before changing print settings.");
  const current = getWorkbookPrintSettings(snapshot), intent = command.intent;
  let patch: Immutable<Partial<WorksheetPrintSettings>>;
  switch (intent.kind) {
    case "setActiveSheetPrintSettings": patch = intent.settings; break;
    case "setPrintAreaFromSelection":
      if (!command.selection.ranges.length) return reject("emptySelection", "Select cells for the print area.");
      patch = {printArea: command.selection.ranges.map(range => {
        const bounds = normalizeBounds(range); return {start: bounds.topLeft, end: bounds.bottomRight};
      })}; break;
    case "clearPrintArea": patch = {printArea: undefined}; break;
    case "clearManualPageBreaks": patch = {manualRowBreaks: undefined, manualColumnBreaks: undefined}; break;
    case "clearRepeatTitleRows": patch = {repeatRows: undefined}; break;
    case "clearRepeatTitleColumns": patch = {repeatColumns: undefined}; break;
    case "clearRepeatTitles": patch = {repeatRows: undefined, repeatColumns: undefined}; break;
    case "setRepeatTitleRowsFromSelection":
    case "setRepeatTitleColumnsFromSelection": {
      if (!command.selection.ranges.length) return reject("emptySelection", "Select cells for repeat titles.");
      const axis = intent.kind === "setRepeatTitleRowsFromSelection" ? "row" : "col";
      const bounds = command.selection.ranges.map(normalizeBounds);
      const range = {start: Math.min(...bounds.map(range => range.topLeft[axis])), end: Math.max(...bounds.map(range => range.bottomRight[axis]))};
      patch = axis === "row" ? {repeatRows: range} : {repeatColumns: range}; break;
    }
    case "addManualPageBreak":
    case "moveManualPageBreak":
    case "removeManualPageBreak": {
      if (intent.axis !== "row" && intent.axis !== "column") return reject("invalidPageBreak", "Choose a row or column break.");
      const key = intent.axis === "row" ? "manualRowBreaks" : "manualColumnBreaks";
      const limit = intent.axis === "row" ? sheet.rows : sheet.columns;
      const breaks = current[key] ?? [];
      const index = intent.kind === "moveManualPageBreak" ? intent.toIndex : intent.index;
      if (!Number.isInteger(index) || index <= 0 || index >= limit) return reject("invalidPageBreak", "The page break is outside its worksheet.");
      let next: readonly number[];
      if (intent.kind === "moveManualPageBreak") {
        if (!breaks.includes(intent.fromIndex) || breaks.includes(index)) return reject("invalidPageBreak", "The page break cannot be moved there.");
        next = breaks.map(value => value === intent.fromIndex ? index : value);
      } else if (intent.kind === "addManualPageBreak") next = breaks.includes(index) ? breaks : [...breaks, index];
      else next = breaks.filter(value => value !== index);
      patch = {[key]: next.length ? [...next].sort((a, b) => a - b) : undefined}; break;
    }
    case "clearHeaderFooter": patch = {headerFooter: undefined}; break;
    case "setHeaderFooterField":
    case "clearHeaderFooterField": {
      if (!["header", "footer"].includes(intent.location) || !["left", "center", "right"].includes(intent.alignment))
        return reject("invalidHeaderFooter", "Choose a header/footer field.");
      const fields = {...current.headerFooter?.[intent.location]};
      if (intent.kind === "setHeaderFooterField") fields[intent.alignment] = intent.field;
      else delete fields[intent.alignment];
      const next = {...current.headerFooter};
      if (Object.keys(fields).length) next[intent.location] = fields;
      else delete next[intent.location];
      patch = {headerFooter: Object.keys(next).length ? next : undefined}; break;
    }
    default: return reject("invalidPrintCommand", "Unknown print command.");
  }
  // Keep invalid authored input intact for the workbook's strict decoder. Only
  // absent optional fields are removed; no clipping or silent value repair.
  const settings = {...current, ...patch};
  for (const key of ["printArea", "manualRowBreaks", "manualColumnBreaks", "repeatRows", "repeatColumns", "headerFooter"] as const)
    if (settings[key] === undefined) delete settings[key];
  if (JSON.stringify(settings) === JSON.stringify(current))
    return {status: "prepared" as const, command: {kind: "workbook.batch" as const, commands: []}};
  const {printArea, manualRowBreaks, manualColumnBreaks, ...rest} = settings;
  if ([printArea, manualRowBreaks, manualColumnBreaks].some(value => value !== undefined && !Array.isArray(value)))
    return reject("invalidPrintSettings", "Print ranges and page breaks must be arrays.");
  const next: WorkbookCommand = {kind: "sheet.setPrintSettings", sheetId: command.sheetId, settings: {
    ...rest,
    ...(printArea ? {printArea: printArea.map(range => ({start: {...range.start}, end: {...range.end}}))} : {}),
    ...(manualRowBreaks ? {manualRowBreaks: [...manualRowBreaks]} : {}),
    ...(manualColumnBreaks ? {manualColumnBreaks: [...manualColumnBreaks]} : {}),
  }};
  return {status: "prepared" as const, command: next};
}
