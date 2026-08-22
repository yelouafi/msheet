import { SpreadsheetError } from "@msheet/core/errors";
import type {
  CellCommentThread,
  BorderEdge,
  CellCoord,
  CellFormat,
  CellHyperlink,
  CellNote,
  CellSource,
  CellValue,
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
} from "@msheet/core/types";
import { cloneCellCommentThread } from "@msheet/core/threaded-comments";
import { cloneCellFormat } from "@msheet/core/cell-format";
import { cloneBorderEdges } from "@msheet/core/borders";
import { isNumericValue, numericToCanonicalString } from "@msheet/core/numeric";
import { cloneConditionalFormatRules } from "@msheet/conditional-formatting";
import { cloneDataValidationRules } from "@msheet/workbook";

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

export interface SpreadsheetClipboardCell {
  calculatedValue?: CellValue;
  commentThread?: CellCommentThread;
  hyperlink?: CellHyperlink;
  input: string;
  format?: CellFormat;
  materializedValue?: SpreadsheetClipboardMaterializedValue;
  note?: CellNote;
  valueText?: string;
}

export interface SpreadsheetClipboardMaterializedValue {
  value: CellValue;
  source?: Exclude<CellSource, { kind: "formula" }>;
}

export interface SpreadsheetClipboard {
  cells: Record<string, SpreadsheetClipboardCell | null>;
  borderEdges?: Record<string, BorderEdge>;
  conditionalFormats?: ConditionalFormatRule[];
  dataValidationRules?: DataValidationRule[];
  columnWidths?: Record<number, number | null>;
  ranges?: SelectionRange[];
  bounds: { topLeft: CellCoord; bottomRight: CellCoord };
  sourceSheetId: string;
}

export interface SpreadsheetClipboardPayload {
  clipboard: SpreadsheetClipboard;
  clipboardMode: "copy" | "cut";
}

export function cloneClipboardCell(
  cell: SpreadsheetClipboardCell | null,
): SpreadsheetClipboardCell | null {
  if (!cell) return null;
  return {
    calculatedValue: cell.calculatedValue === undefined
      ? undefined
      : cloneClipboardCellValue(cell.calculatedValue),
    commentThread: cloneCellCommentThread(cell.commentThread),
    input: cell.input,
    format: cloneCellFormat(cell.format),
    hyperlink: cloneClipboardCellHyperlink(cell.hyperlink),
    note: cell.note ? { ...cell.note } : undefined,
    ...(cell.materializedValue
      ? {
          materializedValue: {
            value: cloneClipboardCellValue(cell.materializedValue.value),
            ...(cell.materializedValue.source
              ? { source: { ...cell.materializedValue.source } }
              : {}),
          },
        }
      : {}),
    valueText: cell.valueText,
  };
}

export function cloneClipboardCellHyperlink(
  hyperlink: CellHyperlink | undefined,
): CellHyperlink | undefined {
  if (!hyperlink) return undefined;
  return hyperlink.kind === "range"
    ? {
        ...hyperlink,
        range: {
          start: { ...hyperlink.range.start },
          end: { ...hyperlink.range.end },
        },
      }
    : { ...hyperlink };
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

function cloneClipboardCellValue(value: CellValue): CellValue {
  if (value instanceof SpreadsheetError) {
    return new SpreadsheetError(value.type, value.message);
  }
  return isNumericValue(value) ? { ...value } : value;
}

export function cloneClipboard(
  clipboard: SpreadsheetClipboard,
): SpreadsheetClipboard {
  const cells: Record<string, SpreadsheetClipboardCell | null> = {};
  for (const [key, cell] of Object.entries(clipboard.cells)) {
    cells[key] = cloneClipboardCell(cell);
  }
  return {
    cells,
    borderEdges: cloneBorderEdges(clipboard.borderEdges),
    conditionalFormats: cloneConditionalFormatRules(clipboard.conditionalFormats),
    dataValidationRules: cloneDataValidationRules(clipboard.dataValidationRules),
    columnWidths: clipboard.columnWidths ? { ...clipboard.columnWidths } : undefined,
    ranges: clipboard.ranges?.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
    bounds: {
      topLeft: { ...clipboard.bounds.topLeft },
      bottomRight: { ...clipboard.bounds.bottomRight },
    },
    sourceSheetId: clipboard.sourceSheetId,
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
