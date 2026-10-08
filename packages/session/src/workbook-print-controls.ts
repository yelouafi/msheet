import {colToLetter} from "@msheet/core/cell-address";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import {formatCellRange} from "./conditional-format-ranges";
import type {
  SpreadsheetPrintReadModel, SpreadsheetPrintPageBreakAxis,
  SpreadsheetPrintHeaderFooterLocation, SpreadsheetPrintHeaderFooterReadModel,
  SpreadsheetPrintRepeatTitleAxisReadModel,
} from "./print-read-model";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPrintSettings} from "./workbook-print-settings";

type Controls = Pick<SpreadsheetPrintReadModel, "activeSheetPrintArea" | "activeSheetPageBreaks" | "activeSheetRepeatTitles" | "activeSheetHeaderFooter">;

/** Selection, permissions and authored print settings from one captured version. */
export function getWorkbookPrintControlsReadModel(snapshot: WorkbookSessionSnapshot) {
  const settings = getWorkbookPrintSettings(snapshot), sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  const enabled = snapshot.editing === null && !sheet.protection;
  const canSet = enabled && snapshot.selection.ranges.length > 0;
  const printArea = settings.printArea ?? [], rowBreaks = settings.manualRowBreaks ?? [], columnBreaks = settings.manualColumnBreaks ?? [];
  const {activeCell} = snapshot.selection;
  const breaks = (axis: SpreadsheetPrintPageBreakAxis, values: readonly number[]) => values.map(index => ({
    axis, index, label: axis === "row" ? String(index + 1) : colToLetter(index),
    removeCommand: {kind: "removeManualPageBreak" as const, axis, index},
  }));
  const repeat = (axis: SpreadsheetPrintPageBreakAxis): SpreadsheetPrintRepeatTitleAxisReadModel => {
    const rows = axis === "row", range = rows ? settings.repeatRows : settings.repeatColumns;
    const label = rows ? (value: number) => String(value + 1) : colToLetter;
    return {
      ...(range ? {range: {...range}} : {}),
      rangeText: range ? range.start === range.end ? label(range.start) : `${label(range.start)}:${label(range.end)}` : "",
      setFromSelection: {enabled: canSet, command: {kind: rows ? "setRepeatTitleRowsFromSelection" : "setRepeatTitleColumnsFromSelection"}},
      clear: {enabled: enabled && range !== undefined, command: {kind: rows ? "clearRepeatTitleRows" : "clearRepeatTitleColumns"}},
    };
  };
  const headerFooter = (location: SpreadsheetPrintHeaderFooterLocation): SpreadsheetPrintHeaderFooterReadModel["header"] => {
    const field = (alignment: "left" | "center" | "right") => {
      const value = settings.headerFooter?.[location]?.[alignment];
      return {location, alignment, ...(value ? {field: {...value}} : {}),
        clear: {enabled: enabled && value !== undefined, command: {kind: "clearHeaderFooterField" as const, location, alignment}}};
    };
    return {left: field("left"), center: field("center"), right: field("right")};
  };
  const controls: Immutable<Controls> = {
    activeSheetPrintArea: {
      ranges: printArea, rangeText: printArea.map(formatCellRange).join(", "),
      setFromSelection: {enabled: canSet, command: {kind: "setPrintAreaFromSelection"}},
      clear: {enabled: enabled && printArea.length > 0, command: {kind: "clearPrintArea"}},
    },
    activeSheetPageBreaks: {
      rowLimit: sheet.rows, columnLimit: sheet.columns,
      rowBreaks: breaks("row", rowBreaks), columnBreaks: breaks("column", columnBreaks),
      insertRowAtActiveCell: {enabled: enabled && activeCell.row > 0 && activeCell.row < sheet.rows && !rowBreaks.includes(activeCell.row),
        command: {kind: "addManualPageBreak", axis: "row", index: activeCell.row}},
      insertColumnAtActiveCell: {enabled: enabled && activeCell.col > 0 && activeCell.col < sheet.columns && !columnBreaks.includes(activeCell.col),
        command: {kind: "addManualPageBreak", axis: "column", index: activeCell.col}},
      clearAll: {enabled: enabled && (rowBreaks.length > 0 || columnBreaks.length > 0), command: {kind: "clearManualPageBreaks"}},
    },
    activeSheetRepeatTitles: {
      rows: repeat("row"), columns: repeat("column"),
      clearAll: {enabled: enabled && (settings.repeatRows !== undefined || settings.repeatColumns !== undefined), command: {kind: "clearRepeatTitles"}},
    },
    activeSheetHeaderFooter: {
      header: headerFooter("header"), footer: headerFooter("footer"),
      clearAll: {enabled: enabled && settings.headerFooter !== undefined, command: {kind: "clearHeaderFooter"}},
    },
  };
  return ownData({enabled, activeSettings: settings, locale: snapshot.workbook.settings.locale, scope: snapshot.printScope,
    scopeOptions: [{id: "selection" as const, enabled: snapshot.selection.ranges.length > 0}, {id: "active-sheet" as const, enabled: true},
      {id: "workbook" as const, enabled: snapshot.workbook.sheets.some(sheet => sheet.visibility === "visible")}], ...controls});
}
