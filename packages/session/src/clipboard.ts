import { SpreadsheetError } from "@msheet/core/errors";
import type {
  CellCoord,
  CellValue,
  SelectionRange,
} from "@msheet/core/types";
import { isNumericValue, numericToCanonicalString } from "@msheet/core/numeric";
import {
  cloneWorkbookRangeTransferPayload,
  cloneWorkbookCellMaterialization,
  cloneWorkbookCellTransferPayload,
  isWorkbookRangeMoveDestinationWrite,
  isWorkbookRangeTransferPayload,
  WORKBOOK_CELL_TRANSFER_FIELDS,
  type WorkbookCellMaterialization,
  type WorkbookCellTransferPayload,
  type WorkbookRangeTransferPayload,
  type WorkbookRuntimeIdentity,
} from "@msheet/workbook";

export const SPREADSHEET_CLIPBOARD_MIME = "application/x-msheet";
export type SpreadsheetPasteSpecialMode =
  | "values"
  | "formats"
  | "formula"
  | "validation"
  | "column-width";

export type SpreadsheetPasteSpecialOperation =
  | "none"
  | "add"
  | "subtract"
  | "multiply"
  | "divide";

export interface SpreadsheetPasteSpecialOptions {
  mode: SpreadsheetPasteSpecialMode;
  operation: SpreadsheetPasteSpecialOperation;
  skipBlanks: boolean;
  transpose: boolean;
}

export const DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS: SpreadsheetPasteSpecialOptions = {
  mode: "values",
  operation: "none",
  skipBlanks: false,
  transpose: false,
};

export type SpreadsheetClipboardInsertShift = "down" | "right";

export interface SpreadsheetClipboardCell extends WorkbookCellTransferPayload {
  calculatedValue?: CellValue;
  materializedValue?: SpreadsheetClipboardMaterializedValue;
  valueText?: string;
}

export type SpreadsheetClipboardMaterializedValue = WorkbookCellMaterialization;

export type SpreadsheetClipboard = WorkbookRangeTransferPayload<SpreadsheetClipboardCell> & {
  ranges?: SelectionRange[];
  bounds: { topLeft: CellCoord; bottomRight: CellCoord };
  sourceSheetId: string;
  /** Captured formula host for detached copy placement after rename/removal. */
  sourceSheetName: string;
  /**
   * Identity-only provenance used to follow a live source-sheet rename without
   * turning Copy into a revision-gated move. Missing/foreign identities keep
   * using `sourceSheetName` as a detached snapshot host.
   */
  copySource?: {
    runtimeIdentity: WorkbookRuntimeIdentity;
  };
  cutSource?: {
    runtimeIdentity: WorkbookRuntimeIdentity;
    runtimeRevision: number;
  };
};

export interface SpreadsheetClipboardPayload {
  clipboard: SpreadsheetClipboard;
  clipboardMode: "copy" | "cut";
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isRuntimeClipboardCoord(value: unknown): value is CellCoord {
  return isRecord(value)
    && Number.isSafeInteger(value.row)
    && (value.row as number) >= 0
    && Number.isSafeInteger(value.col)
    && (value.col as number) >= 0;
}

function isRuntimeClipboardRange(value: unknown): value is SelectionRange {
  return isRecord(value)
    && isRuntimeClipboardCoord(value.start)
    && isRuntimeClipboardCoord(value.end);
}

function parseRelativeCellKey(key: string): CellCoord | null {
  const match = /^(0|[1-9]\d*),(0|[1-9]\d*)$/.exec(key);
  if (!match) return null;
  const row = Number(match[1]);
  const col = Number(match[2]);
  return Number.isSafeInteger(row) && Number.isSafeInteger(col)
    ? { row, col }
    : null;
}

function isRuntimeClipboardCell(
  value: unknown,
  sourceSheetId: string,
): value is SpreadsheetClipboardCell {
  if (!isRecord(value)) return false;
  const allowedFields = {
    input: true,
    format: true,
    hyperlink: true,
    note: true,
    commentThread: true,
    calculatedValue: true,
    materializedValue: true,
    valueText: true,
  } satisfies Record<keyof SpreadsheetClipboardCell, true>;
  if (Object.keys(value).some((field) => !Object.prototype.hasOwnProperty.call(
    allowedFields,
    field,
  ))) return false;
  const transferPayload = Object.fromEntries(
    WORKBOOK_CELL_TRANSFER_FIELDS.flatMap((field) => (
      Object.prototype.hasOwnProperty.call(value, field)
        ? [[field, value[field]]]
        : []
    )),
  );
  const materializedValue = value.materializedValue;
  const candidate = {
    kind: "transfer",
    sheetId: sourceSheetId,
    row: 0,
    col: 0,
    payload: transferPayload,
    ...(materializedValue === undefined
      ? {}
      : { materialization: materializedValue }),
  };
  if (!isWorkbookRangeMoveDestinationWrite(candidate)) return false;
  if (value.valueText !== undefined && typeof value.valueText !== "string") {
    return false;
  }
  if (
    value.calculatedValue !== undefined
    && !isWorkbookRangeMoveDestinationWrite({
      kind: "transfer",
      sheetId: sourceSheetId,
      row: 0,
      col: 0,
      payload: transferPayload,
      materialization: { value: value.calculatedValue },
    })
  ) return false;
  try {
    cloneClipboardCell(value as unknown as SpreadsheetClipboardCell);
    return true;
  } catch {
    return false;
  }
}

/**
 * Total JavaScript-runtime guard for Session clipboard payloads.
 *
 * Workbook owns the atomic move itself, while Session must validate the host
 * envelope before cloning it or deriving destination writes from it.
 */
export function isSpreadsheetClipboardPayload(
  value: unknown,
): value is SpreadsheetClipboardPayload {
  try {
    if (
      !isRecord(value)
      || (value.clipboardMode !== "copy" && value.clipboardMode !== "cut")
      || !isRecord(value.clipboard)
    ) return false;
    const clipboard = value.clipboard;
    const transferCandidate: unknown = clipboard;
    if (
      typeof clipboard.sourceSheetId !== "string"
      || typeof clipboard.sourceSheetName !== "string"
      || clipboard.sourceSheetName.trim() === ""
      || !isRecord(clipboard.bounds)
      || !isRuntimeClipboardCoord(clipboard.bounds.topLeft)
      || !isRuntimeClipboardCoord(clipboard.bounds.bottomRight)
      || clipboard.bounds.topLeft.row > clipboard.bounds.bottomRight.row
      || clipboard.bounds.topLeft.col > clipboard.bounds.bottomRight.col
      || !isWorkbookRangeTransferPayload(
        transferCandidate,
        (cell): cell is SpreadsheetClipboardCell => (
          isRuntimeClipboardCell(cell, clipboard.sourceSheetId as string)
        ),
      )
    ) return false;
    const transfer = transferCandidate as WorkbookRangeTransferPayload<
      SpreadsheetClipboardCell
    >;

    const rowCount = clipboard.bounds.bottomRight.row
      - clipboard.bounds.topLeft.row + 1;
    const colCount = clipboard.bounds.bottomRight.col
      - clipboard.bounds.topLeft.col + 1;
    if (
      !Number.isSafeInteger(rowCount)
      || !Number.isSafeInteger(colCount)
      || !Number.isSafeInteger(rowCount * colCount)
    ) return false;

    const isRelativeRange = (range: unknown): boolean => (
      isRuntimeClipboardRange(range)
      && range.start.row < rowCount
      && range.end.row < rowCount
      && range.start.col < colCount
      && range.end.col < colCount
    );
    if (
      clipboard.ranges !== undefined
      && (
        !Array.isArray(clipboard.ranges)
        || !clipboard.ranges.every(isRelativeRange)
      )
    ) return false;
    for (const rule of [
      ...(transfer.conditionalFormats ?? []),
      ...(transfer.dataValidationRules ?? []),
    ]) {
      if (!rule.ranges.every(isRelativeRange)) return false;
    }

    for (const [key, cell] of Object.entries(transfer.cells)) {
      const coord = parseRelativeCellKey(key);
      if (
        !coord
        || coord.row >= rowCount
        || coord.col >= colCount
        || (cell !== null && !isRuntimeClipboardCell(cell, clipboard.sourceSheetId))
      ) return false;
    }

    if (clipboard.copySource !== undefined) {
      if (
        !isRecord(clipboard.copySource)
        || !isRecord(clipboard.copySource.runtimeIdentity)
      ) return false;
    }

    if (clipboard.cutSource !== undefined) {
      if (
        !isRecord(clipboard.cutSource)
        || !isRecord(clipboard.cutSource.runtimeIdentity)
        || !Number.isSafeInteger(clipboard.cutSource.runtimeRevision)
        || (clipboard.cutSource.runtimeRevision as number) < 0
      ) return false;
    }

    return true;
  } catch {
    return false;
  }
}

export function cloneClipboardCell(
  cell: SpreadsheetClipboardCell | null,
): SpreadsheetClipboardCell | null {
  if (!cell) return null;
  return {
    ...cloneWorkbookCellTransferPayload(cell),
    calculatedValue: cell.calculatedValue === undefined
      ? undefined
      : cloneWorkbookCellMaterialization({ value: cell.calculatedValue }).value,
    ...(cell.materializedValue
      ? {
          materializedValue: cloneWorkbookCellMaterialization(cell.materializedValue),
        }
      : {}),
    valueText: cell.valueText,
  };
}

export function isSpreadsheetPasteSpecialMode(
  value: unknown,
): value is SpreadsheetPasteSpecialMode {
  return value === "values"
    || value === "formats"
    || value === "formula"
    || value === "validation"
    || value === "column-width";
}

export function isSpreadsheetPasteSpecialOperation(
  value: unknown,
): value is SpreadsheetPasteSpecialOperation {
  return value === "none"
    || value === "add"
    || value === "subtract"
    || value === "multiply"
    || value === "divide";
}

export function isSpreadsheetPasteSpecialOptions(
  value: unknown,
): value is SpreadsheetPasteSpecialOptions {
  return Boolean(
    value
    && typeof value === "object"
    && "mode" in value
    && isSpreadsheetPasteSpecialMode(value.mode)
    && "operation" in value
    && isSpreadsheetPasteSpecialOperation(value.operation)
    && "skipBlanks" in value
    && typeof value.skipBlanks === "boolean"
    && "transpose" in value
    && typeof value.transpose === "boolean",
  );
}

export function normalizeSpreadsheetPasteSpecialOptions(
  input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
): SpreadsheetPasteSpecialOptions {
  const options = typeof input === "string"
    ? { ...DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS, mode: input }
    : { ...input };
  if (options.mode === "formats" || options.mode === "validation" || options.mode === "column-width") {
    options.operation = "none";
  }
  if (options.mode === "column-width") {
    options.skipBlanks = false;
    options.transpose = false;
  }
  return options;
}

export function isSpreadsheetClipboardCellBlank(
  cell: SpreadsheetClipboardCell | null | undefined,
): boolean {
  if (!cell) return true;
  if (cell.input !== "") return false;
  const value = cell.materializedValue?.value ?? cell.calculatedValue;
  return value === null || value === undefined;
}

export function cloneClipboard(
  clipboard: SpreadsheetClipboard,
): SpreadsheetClipboard {
  return {
    ...cloneWorkbookRangeTransferPayload(clipboard, cloneClipboardCell),
    ranges: clipboard.ranges?.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
    bounds: {
      topLeft: { ...clipboard.bounds.topLeft },
      bottomRight: { ...clipboard.bounds.bottomRight },
    },
    sourceSheetId: clipboard.sourceSheetId,
    sourceSheetName: clipboard.sourceSheetName,
    ...(clipboard.copySource
      ? {
          copySource: {
            runtimeIdentity: clipboard.copySource.runtimeIdentity,
          },
        }
      : {}),
    ...(clipboard.cutSource
      ? {
          cutSource: {
            runtimeIdentity: clipboard.cutSource.runtimeIdentity,
            runtimeRevision: clipboard.cutSource.runtimeRevision,
          },
        }
      : {}),
  };
}

export function cloneClipboardPayload(
  payload: SpreadsheetClipboardPayload,
): SpreadsheetClipboardPayload {
  return {
    clipboard: cloneClipboard(payload.clipboard),
    clipboardMode: payload.clipboardMode,
  };
}

function escapeTSVField(value: string): string {
  if (/[\"\t\r\n]/.test(value)) {
    return `"${value.replace(/"/g, "\"\"")}"`;
  }
  return value;
}

export function stringifyTSV(rows: string[][]): string {
  return rows.map((row) => row.map(escapeTSVField).join("\t")).join("\n");
}

export function parseTSV(text: string): string[][] {
  if (text === "") return [];

  const rows: string[][] = [[]];
  let fieldParts: string[] | null = null;
  let fieldIsEmpty = true;
  let inQuotes = false;
  let segmentStart = 0;

  const appendSegment = (end: number): void => {
    if (end <= segmentStart) return;
    (fieldParts ??= []).push(text.slice(segmentStart, end));
    fieldIsEmpty = false;
  };

  const finishField = (end: number): void => {
    const tail = text.slice(segmentStart, end);
    if (fieldParts) {
      if (tail !== "") fieldParts.push(tail);
      rows[rows.length - 1]!.push(fieldParts.join(""));
    } else {
      rows[rows.length - 1]!.push(tail);
    }
    fieldParts = null;
    fieldIsEmpty = true;
  };

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === "\"") {
        if (i + 1 < text.length && text[i + 1] === "\"") {
          appendSegment(i);
          (fieldParts ??= []).push("\"");
          fieldIsEmpty = false;
          i++;
          segmentStart = i + 1;
        } else {
          appendSegment(i);
          inQuotes = false;
          segmentStart = i + 1;
        }
      }
      continue;
    }

    if (ch === "\"" && fieldIsEmpty) {
      inQuotes = true;
      segmentStart = i + 1;
      continue;
    }

    if (ch === "\t") {
      finishField(i);
      segmentStart = i + 1;
      continue;
    }

    if (ch === "\r" || ch === "\n") {
      finishField(i);
      if (ch === "\r" && i + 1 < text.length && text[i + 1] === "\n") {
        i++;
      }
      rows.push([]);
      segmentStart = i + 1;
      continue;
    }

    fieldIsEmpty = false;
  }

  finishField(text.length);

  const lastRow = rows[rows.length - 1];
  if (lastRow.length === 1 && lastRow[0] === "" && /(?:\r?\n)$/.test(text)) {
    rows.pop();
  }

  return rows;
}

export function cellValueToClipboardText(value: CellValue): string {
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (isNumericValue(value)) return numericToCanonicalString(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (value instanceof SpreadsheetError) return value.toString();
  return "";
}
