import { SpreadsheetError } from "@msheet/core/errors";
import type {
  BorderEdge,
  CellCoord,
  CellFormat,
  CellSource,
  CellValue,
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
} from "@msheet/core/types";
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

export type SpreadsheetClipboardInsertShift = "down" | "right";

export interface SpreadsheetClipboardCell {
  input: string;
  format?: CellFormat;
  materializedValue?: SpreadsheetClipboardMaterializedValue;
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
    input: cell.input,
    format: cloneCellFormat(cell.format),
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
