import type { SpreadsheetDocumentState } from "./document-state";
import type {
  NamedRange,
  CellData,
  SelectionRange,
  SheetObject,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import { cloneCellFormat } from "@msheet/core/cell-format";
import { cloneConditionalFormatRules } from "@msheet/conditional-formatting";
import { cloneWorksheetFilter } from "@msheet/core/worksheet-filters";
import { cloneBorderEdges } from "@msheet/core/borders";
import { cloneNamedRanges } from "@msheet/core/named-ranges";
import { cloneSpreadsheetTables } from "@msheet/core/tables";
import { cloneSheetObjects } from "@msheet/core/sheet-objects";
import { cloneWorksheetOutlineGroups } from "@msheet/core/worksheet-outline";
import { cloneWorksheetPrintSettings } from "./print-settings";
import { cloneWorksheetProtection } from "./protection";
import { cloneCellCommentThread } from "./threaded-comments";
import { cloneDataValidationRules } from "./data-validation";
import {
  clonePivotSources,
  cloneSpreadsheetPivotTables,
  type PivotSource,
  type PivotSourceId,
  type PivotTableId,
  type SpreadsheetPivotTable,
} from "./pivot";

export interface DocumentSnapshot {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  pivotSources?: Record<PivotSourceId, PivotSource>;
  pivotTables?: Record<PivotTableId, SpreadsheetPivotTable>;
  sheetObjects?: Record<string, SheetObject>;
  config: { rows: number; cols: number };
}

export interface CellRangeSnapshot {
  cells: Record<string, CellData>;
  config: { rows: number; cols: number };
  range: SelectionRange;
  sheetGridSizes: Record<string, {
    gridCols?: number;
    gridRows?: number;
  }>;
  sheetId: string;
}

/** Deep clone the cells of all sheets (for snapshotting) */
export function cloneWorksheet(sheet: Worksheet): Worksheet {
  const clone: Worksheet = {
    ...sheet,
    borderEdges: cloneBorderEdges(sheet.borderEdges),
    cells: { ...sheet.cells },
    merges: { ...sheet.merges },
    columnWidths: { ...sheet.columnWidths },
    rowHeights: { ...sheet.rowHeights },
    hiddenColumns: { ...(sheet.hiddenColumns ?? {}) },
    hiddenRows: { ...(sheet.hiddenRows ?? {}) },
    filteredRows: { ...(sheet.filteredRows ?? {}) },
    rowGroups: cloneWorksheetOutlineGroups(sheet.rowGroups),
    columnGroups: cloneWorksheetOutlineGroups(sheet.columnGroups),
    frozenRows: sheet.frozenRows ?? 0,
    frozenColumns: sheet.frozenColumns ?? 0,
    filters: cloneWorksheetFilter(sheet.filters),
    conditionalFormats: cloneConditionalFormatRules(sheet.conditionalFormats),
    dataValidationRules: cloneDataValidationRules(sheet.dataValidationRules),
    printSettings: cloneWorksheetPrintSettings(sheet.printSettings),
    protection: cloneWorksheetProtection(sheet.protection),
  };
  for (const [key, cell] of Object.entries(clone.cells)) {
    clone.cells[key] = cloneDocumentCell(cell);
  }
  for (const [key, region] of Object.entries(clone.merges)) {
    clone.merges[key] = {
      start: { ...region.start },
      end: { ...region.end },
    };
  }
  return clone;
}

function cloneSheets(sheets: Record<string, Worksheet>): Record<string, Worksheet> {
  const result: Record<string, Worksheet> = {};
  for (const [id, sheet] of Object.entries(sheets)) {
    result[id] = cloneWorksheet(sheet);
  }
  return result;
}

export function cloneDocumentCell(cell: CellData): CellData {
  return {
    ...cell,
    format: cloneCellFormat(cell.format),
    source: cell.source ? { ...cell.source } : undefined,
    hyperlink: cell.hyperlink?.kind === "range"
      ? {
          ...cell.hyperlink,
          range: {
            start: { ...cell.hyperlink.range.start },
            end: { ...cell.hyperlink.range.end },
          },
        }
      : cell.hyperlink ? { ...cell.hyperlink } : undefined,
    note: cell.note ? { ...cell.note } : undefined,
    commentThread: cloneCellCommentThread(cell.commentThread),
    spill: cell.spill?.kind === "child"
      ? {
          kind: "child",
          anchor: { ...cell.spill.anchor },
        }
      : cell.spill?.kind === "anchor"
        ? {
            kind: "anchor",
            width: cell.spill.width,
            height: cell.spill.height,
          }
        : undefined,
  };
}

export function cloneDocument(
  document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables" | "config"> & {
    pivotSources?: Record<PivotSourceId, PivotSource>;
    pivotTables?: Record<PivotTableId, SpreadsheetPivotTable>;
    sheetObjects?: Record<string, SheetObject>;
  },
): DocumentSnapshot {
  return {
    sheets: cloneSheets(document.sheets),
    sheetOrder: [...document.sheetOrder],
    namedRanges: cloneNamedRanges(document.namedRanges),
    tables: cloneSpreadsheetTables(document.tables),
    pivotSources: clonePivotSources(document.pivotSources),
    pivotTables: cloneSpreadsheetPivotTables(document.pivotTables),
    sheetObjects: cloneSheetObjects(document.sheetObjects),
    config: { ...document.config },
  };
}
