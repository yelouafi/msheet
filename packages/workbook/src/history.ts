import type { SpreadsheetDocumentState } from "./document-state";
import type { NamedRange, Worksheet } from "@msheet/core/types";
import { MAX_UNDO_STACK } from "./config";
import { cloneCellFormat } from "./cell-format";
import { cloneConditionalFormatRules } from "./conditional-formatting";
import { cloneWorksheetFilter } from "./filters";
import { cloneBorderEdges } from "./formatting";
import { cloneNamedRanges } from "./named-ranges";

export interface DocumentSnapshot {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
}

export interface HistoryEntry {
  before: DocumentSnapshot;
  after: DocumentSnapshot;
}

export interface HistoryState {
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
}

/** Deep clone the cells of all sheets (for snapshotting) */
export function cloneSheets(sheets: Record<string, Worksheet>): Record<string, Worksheet> {
  const result: Record<string, Worksheet> = {};
  for (const [id, sheet] of Object.entries(sheets)) {
    result[id] = {
      ...sheet,
      borderEdges: cloneBorderEdges(sheet.borderEdges),
      cells: { ...sheet.cells },
      merges: { ...sheet.merges },
      columnWidths: { ...sheet.columnWidths },
      rowHeights: { ...sheet.rowHeights },
      hiddenColumns: { ...(sheet.hiddenColumns ?? {}) },
      hiddenRows: { ...(sheet.hiddenRows ?? {}) },
      filteredRows: { ...(sheet.filteredRows ?? {}) },
      filters: cloneWorksheetFilter(sheet.filters),
      conditionalFormats: cloneConditionalFormatRules(sheet.conditionalFormats),
    };
    for (const [key, cell] of Object.entries(result[id].cells)) {
      result[id].cells[key] = {
        ...cell,
        format: cloneCellFormat(cell.format),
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
    for (const [key, region] of Object.entries(result[id].merges)) {
      result[id].merges[key] = {
        start: { ...region.start },
        end: { ...region.end },
      };
    }
  }
  return result;
}

export function cloneDocument(
  document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges">,
): DocumentSnapshot {
  return {
    sheets: cloneSheets(document.sheets),
    sheetOrder: [...document.sheetOrder],
    namedRanges: cloneNamedRanges(document.namedRanges),
  };
}

/**
 * Wrap a mutating action to support undo/redo.
 * Takes a snapshot before, runs the action, takes a snapshot after.
 */
export function withHistory(
  getDocument: () => Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges">,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => void,
): void {
  const before = cloneDocument(getDocument());
  action();
  const after = cloneDocument(getDocument());

  const entry: HistoryEntry = { before, after };
  const undoStack = [...getHistory().undoStack, entry];
  if (undoStack.length > MAX_UNDO_STACK) undoStack.shift();

  setHistory({ undoStack, redoStack: [] });
}

export function undo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setDocument: (document: DocumentSnapshot) => void,
): void {
  const { undoStack, redoStack } = getHistory();
  if (undoStack.length === 0) return;

  const entry = undoStack[undoStack.length - 1];
  const newUndo = undoStack.slice(0, -1);
  const newRedo = [...redoStack, entry];

  setDocument(cloneDocument(entry.before));
  setHistory({ undoStack: newUndo, redoStack: newRedo });
}

export function redo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setDocument: (document: DocumentSnapshot) => void,
): void {
  const { undoStack, redoStack } = getHistory();
  if (redoStack.length === 0) return;

  const entry = redoStack[redoStack.length - 1];
  const newRedo = redoStack.slice(0, -1);
  const newUndo = [...undoStack, entry];

  setDocument(cloneDocument(entry.after));
  setHistory({ undoStack: newUndo, redoStack: newRedo });
}
