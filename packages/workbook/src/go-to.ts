import { labelToCoord, coordToLabel, colToLetter, letterToCol } from "@msheet/core/cell-address";
import { normalizeBounds } from "@msheet/core/bounds";
import { resolveNamedRange as resolveNamedRangeForSheet } from "@msheet/core/named-ranges";
import type {
  CellCoord,
  NamedRange,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import type { SpreadsheetDocumentState } from "./document-state";

export type SpreadsheetGoToErrorCode =
  | "empty"
  | "invalidReference"
  | "unknownName"
  | "unknownSheet"
  | "noCurrentRegion"
  | "noUsedCell"
  | "noMatchingCells";

export interface SpreadsheetGoToReferenceTarget {
  kind: "reference";
  sheetId: string;
  range: SelectionRange;
  label: string;
  wholeAxis?: "column" | "row";
}

export interface SpreadsheetGoToNamedRangeTarget {
  kind: "namedRange";
  name: string;
  sheetId: string;
  range: SelectionRange;
  label: string;
}

export interface SpreadsheetGoToSpecialTarget {
  kind: "special";
  sheetId: string;
  ranges: SelectionRange[];
  label: string;
}

export type SpreadsheetGoToTarget =
  | SpreadsheetGoToReferenceTarget
  | SpreadsheetGoToNamedRangeTarget
  | SpreadsheetGoToSpecialTarget;

export type SpreadsheetGoToResult =
  | {
      ok: true;
      target: SpreadsheetGoToTarget;
    }
  | {
      ok: false;
      code: SpreadsheetGoToErrorCode;
    };

type GoToDocument = Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "config">;

const CELL_REF_RE = /^\$?[A-Z]+\$?\d+$/i;
const COL_REF_RE = /^\$?[A-Z]+$/i;
const ROW_REF_RE = /^\$?\d+$/;

function stripAbsoluteMarkers(value: string): string {
  return value.replace(/\$/g, "");
}

function isCoordInGrid(coord: CellCoord, document: GoToDocument): boolean {
  return (
    Number.isInteger(coord.row)
    && Number.isInteger(coord.col)
    && coord.row >= 0
    && coord.col >= 0
    && coord.row < document.config.rows
    && coord.col < document.config.cols
  );
}

function findSheetByName(document: GoToDocument, name: string): Worksheet | undefined {
  return Object.values(document.sheets).find((sheet) => sheet.name === name)
    ?? Object.values(document.sheets).find((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
}

function splitSheetQualifier(input: string): { sheetName?: string; reference: string } | null {
  let inQuotedSheetName = false;
  for (let index = 0; index < input.length; index += 1) {
    const char = input[index];
    if (char === "'") {
      if (inQuotedSheetName && input[index + 1] === "'") {
        index += 1;
        continue;
      }
      inQuotedSheetName = !inQuotedSheetName;
      continue;
    }

    if (char === "!" && !inQuotedSheetName) {
      const rawSheetName = input.slice(0, index).trim();
      const reference = input.slice(index + 1).trim();
      if (!rawSheetName || !reference) return null;

      const quoted = rawSheetName.match(/^'(.*)'$/);
      const sheetName = quoted
        ? quoted[1].replace(/''/g, "'")
        : rawSheetName;
      return { sheetName, reference };
    }
  }

  if (inQuotedSheetName) return null;
  return { reference: input };
}

function normalizeCellRef(ref: string): string {
  return stripAbsoluteMarkers(ref.trim()).toUpperCase();
}

function parseCellRef(ref: string, document: GoToDocument): CellCoord | null {
  if (!CELL_REF_RE.test(ref.trim())) return null;

  const coord = labelToCoord(normalizeCellRef(ref));
  if (!coord || !isCoordInGrid(coord, document)) return null;
  return coord;
}

function parseColumnRef(ref: string, document: GoToDocument): number | null {
  const normalized = stripAbsoluteMarkers(ref.trim()).toUpperCase();
  if (!COL_REF_RE.test(normalized)) return null;

  const col = letterToCol(normalized);
  return col >= 0 && col < document.config.cols ? col : null;
}

function parseRowRef(ref: string, document: GoToDocument): number | null {
  const normalized = stripAbsoluteMarkers(ref.trim());
  if (!ROW_REF_RE.test(normalized)) return null;

  const row = Number.parseInt(normalized, 10) - 1;
  return row >= 0 && row < document.config.rows ? row : null;
}

function formatRangeLabel(range: SelectionRange, document?: GoToDocument): string {
  const bounds = normalizeBounds(range);
  if (
    document
    && bounds.topLeft.row === 0
    && bounds.bottomRight.row === document.config.rows - 1
  ) {
    return `${colToLetter(bounds.topLeft.col)}:${colToLetter(bounds.bottomRight.col)}`;
  }

  if (
    document
    && bounds.topLeft.col === 0
    && bounds.bottomRight.col === document.config.cols - 1
  ) {
    return `${bounds.topLeft.row + 1}:${bounds.bottomRight.row + 1}`;
  }

  const start = coordToLabel(bounds.topLeft);
  const end = coordToLabel(bounds.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

function quoteSheetNameIfNeeded(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

function formatTargetLabel(
  sheet: Worksheet,
  range: SelectionRange,
  includeSheet: boolean,
  document: GoToDocument,
): string {
  const rangeLabel = formatRangeLabel(range, document);
  return includeSheet ? `${quoteSheetNameIfNeeded(sheet.name)}!${rangeLabel}` : rangeLabel;
}

function parseReference(
  reference: string,
  sheet: Worksheet,
  document: GoToDocument,
  includeSheetLabel: boolean,
): SpreadsheetGoToReferenceTarget | null {
  const parts = reference.split(":");
  if (parts.length > 2 || parts.some((part) => part.trim() === "")) return null;

  if (parts.length === 1) {
    const coord = parseCellRef(parts[0], document);
    if (!coord) return null;

    const range = { start: coord, end: coord };
    return {
      kind: "reference",
      sheetId: sheet.id,
      range,
      label: formatTargetLabel(sheet, range, includeSheetLabel, document),
    };
  }

  const startCell = parseCellRef(parts[0], document);
  const endCell = parseCellRef(parts[1], document);
  if (startCell && endCell) {
    const range = { start: startCell, end: endCell };
    return {
      kind: "reference",
      sheetId: sheet.id,
      range,
      label: formatTargetLabel(sheet, range, includeSheetLabel, document),
    };
  }

  const startCol = parseColumnRef(parts[0], document);
  const endCol = parseColumnRef(parts[1], document);
  if (startCol !== null && endCol !== null) {
    const range = {
      start: { row: 0, col: startCol },
      end: { row: document.config.rows - 1, col: endCol },
    };
    return {
      kind: "reference",
      sheetId: sheet.id,
      range,
      label: formatTargetLabel(sheet, range, includeSheetLabel, document),
      wholeAxis: "column",
    };
  }

  const startRow = parseRowRef(parts[0], document);
  const endRow = parseRowRef(parts[1], document);
  if (startRow !== null && endRow !== null) {
    const range = {
      start: { row: startRow, col: 0 },
      end: { row: endRow, col: document.config.cols - 1 },
    };
    return {
      kind: "reference",
      sheetId: sheet.id,
      range,
      label: formatTargetLabel(sheet, range, includeSheetLabel, document),
      wholeAxis: "row",
    };
  }

  return null;
}

function looksLikeReference(reference: string): boolean {
  const parts = reference.split(":").map((part) => part.trim());
  if (parts.length === 1) return CELL_REF_RE.test(parts[0] ?? "");
  if (parts.length !== 2) return false;

  const [start, end] = parts;
  if (!start || !end) return false;
  return (
    (CELL_REF_RE.test(start) && CELL_REF_RE.test(end))
    || (COL_REF_RE.test(stripAbsoluteMarkers(start)) && COL_REF_RE.test(stripAbsoluteMarkers(end)))
    || (ROW_REF_RE.test(stripAbsoluteMarkers(start)) && ROW_REF_RE.test(stripAbsoluteMarkers(end)))
  );
}

function resolveNamedRange(
  name: string,
  namedRanges: Record<string, NamedRange>,
  activeSheetId: string,
): SpreadsheetGoToNamedRangeTarget | null {
  const namedRange = resolveNamedRangeForSheet(namedRanges, name, activeSheetId);
  if (!namedRange || namedRange.referenceError) return null;

  return {
    kind: "namedRange",
    name: namedRange.name,
    sheetId: namedRange.sheetId,
    range: {
      start: { ...namedRange.start },
      end: { ...namedRange.end },
    },
    label: namedRange.name,
  };
}

export function resolveSpreadsheetGoToTarget(
  input: string,
  document: GoToDocument,
  activeSheetId: string = document.sheetOrder[0],
): SpreadsheetGoToResult {
  const trimmed = input.trim();
  if (!trimmed) return { ok: false, code: "empty" };

  const qualified = splitSheetQualifier(trimmed);
  if (!qualified) return { ok: false, code: "invalidReference" };

  if (!qualified.sheetName) {
    const namedRangeTarget = resolveNamedRange(
      qualified.reference,
      document.namedRanges,
      activeSheetId,
    );
    if (namedRangeTarget) {
      if (!document.sheets[namedRangeTarget.sheetId]) {
        return { ok: false, code: "invalidReference" };
      }
      return { ok: true, target: namedRangeTarget };
    }
  }

  const sheet = qualified.sheetName
    ? findSheetByName(document, qualified.sheetName)
    : document.sheets[activeSheetId];
  if (!sheet) return { ok: false, code: "unknownSheet" };

  const referenceTarget = parseReference(
    qualified.reference,
    sheet,
    document,
    Boolean(qualified.sheetName),
  );
  if (referenceTarget) return { ok: true, target: referenceTarget };

  return {
    ok: false,
    code: qualified.sheetName || looksLikeReference(qualified.reference)
      ? "invalidReference"
      : "unknownName",
  };
}
