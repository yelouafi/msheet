import { labelToCoord, sheetCellKey } from "./cell-address";
import type {
  CellCoord,
  NamedRange,
  NamedRangeScope,
  PivotTableResultReference,
  Worksheet,
} from "./types";

const IDENTIFIER_RE = /^[\p{L}_\\][\p{L}\p{N}_.]*$/u;
const A1_CELL_REF_RE = /^\$?([A-Z]+)\$?(\d+)$/i;
const R1C1_CELL_REF_RE = /^R(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?$/i;
const MAX_NAMED_RANGE_NAME_LENGTH = 255;
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;

function isA1CellReference(name: string): boolean {
  const match = name.match(A1_CELL_REF_RE);
  if (!match || match[1]!.length > 3) return false;
  const coord = labelToCoord(`${match[1]}${match[2]}`);
  return !!coord
    && coord.row >= 0
    && coord.row < MAX_XLSX_ROWS
    && coord.col >= 0
    && coord.col < MAX_XLSX_COLUMNS;
}

export interface NamedRangeInput {
  sheetId: string;
  start: CellCoord;
  end?: CellCoord;
  scope?: NamedRangeScope;
  source?: PivotTableResultReference;
  comment?: string;
}

export interface DefinedNameFormulaInput {
  refersTo: string;
  baseSheetId: string;
  baseCell?: CellCoord;
  scope?: NamedRangeScope;
  comment?: string;
}

export function normalizeNamedRangeKey(name: string): string {
  return name.trim().toUpperCase();
}

export function getNamedRangeScope(namedRange: Pick<NamedRange, "scope">): NamedRangeScope {
  return namedRange.scope?.kind === "worksheet"
    ? { kind: "worksheet", sheetId: namedRange.scope.sheetId }
    : { kind: "workbook" };
}

export function getNamedRangeStorageKey(
  name: string,
  scope: NamedRangeScope = { kind: "workbook" },
): string {
  const normalizedName = normalizeNamedRangeKey(name);
  return scope.kind === "worksheet"
    ? `worksheet:${scope.sheetId}:${normalizedName}`
    : normalizedName;
}

export function resolveNamedRange(
  namedRanges: Record<string, NamedRange>,
  name: string,
  worksheetId?: string | null,
  scope?: NamedRangeScope,
): NamedRange | undefined {
  if (scope) return namedRanges[getNamedRangeStorageKey(name, scope)];
  if (worksheetId) {
    const local = namedRanges[getNamedRangeStorageKey(name, {
      kind: "worksheet",
      sheetId: worksheetId,
    })];
    if (local) return local;
  }
  return namedRanges[getNamedRangeStorageKey(name)];
}

export function isFormulaDefinedName(
  namedRange: NamedRange,
): namedRange is NamedRange & { refersTo: string } {
  return typeof namedRange.refersTo === "string";
}

/** OOXML workbook index zero identifies the current workbook. */
export const CURRENT_WORKBOOK_NAME_QUALIFIER = "[0]";

/**
 * Resolves an explicitly qualified name. A worksheet qualifier selects only
 * that worksheet's local name. The workbook-scoped name is selected only when
 * the qualifier is [0] or matches the configured current workbook identity; unknown or
 * external-workbook qualifiers remain unresolved.
 */
export function resolveQualifiedNamedRange(
  namedRanges: Record<string, NamedRange>,
  name: string,
  qualifier: string,
  sheets: Record<string, Worksheet>,
  workbookName?: string | null,
): NamedRange | undefined {
  const normalizedQualifier = normalizeNamedRangeKey(qualifier);
  if (normalizedQualifier === CURRENT_WORKBOOK_NAME_QUALIFIER)
    return namedRanges[getNamedRangeStorageKey(name)];
  const worksheet = Object.values(sheets).find(
    (sheet) => normalizeNamedRangeKey(sheet.name) === normalizedQualifier,
  );
  if (worksheet) {
    return namedRanges[getNamedRangeStorageKey(name, {
      kind: "worksheet",
      sheetId: worksheet.id,
    })];
  }
  if (
    !workbookName
    || normalizeNamedRangeKey(workbookName) !== normalizedQualifier
  ) {
    return undefined;
  }
  return namedRanges[getNamedRangeStorageKey(name)];
}

export function getVisibleNamedRanges(
  namedRanges: Record<string, NamedRange>,
  worksheetId?: string | null,
): NamedRange[] {
  const visible = new Map<string, NamedRange>();
  for (const namedRange of Object.values(namedRanges)) {
    if (getNamedRangeScope(namedRange).kind === "workbook") {
      visible.set(normalizeNamedRangeKey(namedRange.name), namedRange);
    }
  }
  if (worksheetId) {
    for (const namedRange of Object.values(namedRanges)) {
      const scope = getNamedRangeScope(namedRange);
      if (scope.kind === "worksheet" && scope.sheetId === worksheetId) {
        visible.set(normalizeNamedRangeKey(namedRange.name), namedRange);
      }
    }
  }
  return [...visible.values()];
}

export function isValidNamedRangeName(name: string): boolean {
  const trimmed = name.trim();
  return (
    trimmed.length > 0
    && trimmed.length <= MAX_NAMED_RANGE_NAME_LENGTH
    && IDENTIFIER_RE.test(trimmed)
    && !isA1CellReference(trimmed)
    && !R1C1_CELL_REF_RE.test(trimmed)
    && trimmed.toUpperCase() !== "R"
    && trimmed.toUpperCase() !== "C"
    && trimmed.toUpperCase() !== "TRUE"
    && trimmed.toUpperCase() !== "FALSE"
  );
}

export function normalizeNamedRangeBounds(
  start: CellCoord,
  end: CellCoord = start,
): Pick<NamedRange, "start" | "end"> {
  return {
    start: {
      row: Math.min(start.row, end.row),
      col: Math.min(start.col, end.col),
    },
    end: {
      row: Math.max(start.row, end.row),
      col: Math.max(start.col, end.col),
    },
  };
}

export function createNamedRange(
  name: string,
  input: NamedRangeInput,
): NamedRange {
  const bounds = normalizeNamedRangeBounds(input.start, input.end ?? input.start);
  return {
    name: name.trim(),
    sheetId: input.sheetId,
    start: bounds.start,
    end: bounds.end,
    ...(input.scope?.kind === "worksheet"
      ? { scope: { kind: "worksheet" as const, sheetId: input.scope.sheetId } }
      : input.scope?.kind === "workbook"
        ? { scope: { kind: "workbook" as const } }
        : {}),
    ...(input.source
      ? {
          source: {
            kind: "pivotTableResult",
            pivotTableId: input.source.pivotTableId,
          },
        }
      : {}),
    ...(input.comment?.trim() ? { comment: input.comment.trim() } : {}),
  };
}

export function cloneNamedRanges(
  namedRanges: Record<string, NamedRange>,
): Record<string, NamedRange> {
  const result: Record<string, NamedRange> = {};
  for (const [key, namedRange] of Object.entries(namedRanges)) {
    result[key] = {
      ...namedRange,
      start: { ...namedRange.start },
      end: { ...namedRange.end },
      ...(namedRange.scope?.kind === "worksheet"
        ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
        : namedRange.scope?.kind === "workbook"
          ? { scope: { kind: "workbook" as const } }
          : {}),
      ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
      ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
    };
  }
  return result;
}

export function findNamedRangeForBounds(
  namedRanges: Record<string, NamedRange>,
  sheetId: string,
  start: CellCoord,
  end: CellCoord = start,
  worksheetId?: string | null,
): NamedRange | undefined {
  const bounds = normalizeNamedRangeBounds(start, end);
  const matches = Object.values(namedRanges).filter((namedRange) =>
    !namedRange.referenceError
    && namedRange.sheetId === sheetId
    && namedRange.start.row === bounds.start.row
    && namedRange.start.col === bounds.start.col
    && namedRange.end.row === bounds.end.row
    && namedRange.end.col === bounds.end.col,
  );
  return matches.find((namedRange) => (
    resolveNamedRange(namedRanges, namedRange.name, worksheetId) === namedRange
  ));
}

export function getNamedRangeDependencyKeys(
  namedRange: NamedRange | undefined,
  sheets: Record<string, Worksheet>,
): string[] {
  if (!namedRange || namedRange.referenceError || !sheets[namedRange.sheetId]) return [];

  const keys: string[] = [];
  for (let row = namedRange.start.row; row <= namedRange.end.row; row += 1) {
    for (let col = namedRange.start.col; col <= namedRange.end.col; col += 1) {
      keys.push(sheetCellKey(namedRange.sheetId, row, col));
    }
  }
  return keys;
}
