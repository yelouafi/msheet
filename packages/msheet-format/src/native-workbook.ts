import type { WorkbookDocument } from "@msheet/workbook";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { DEFAULT_COLS, DEFAULT_ROWS } from "@msheet/core/spreadsheet-defaults";
import { isValidNamedRangeName } from "@msheet/core/named-ranges";
import { areWorksheetOutlineGroupsValid } from "@msheet/core/worksheet-outline";
import { normalizeCellCommentThread } from "@msheet/core/threaded-comments";

export const NATIVE_WORKBOOK_FORMAT = "msheet";
export const NATIVE_WORKBOOK_VERSION = 1;
export const NATIVE_WORKBOOK_EXTENSION = ".msheet";
export const NATIVE_WORKBOOK_MIME_TYPE = "application/vnd.msheet+json";

export type NativeWorkbookFormatErrorCode =
  | "invalid-json"
  | "invalid-envelope"
  | "invalid-document"
  | "unsupported-version";

export class NativeWorkbookFormatError extends Error {
  constructor(
    public readonly code: NativeWorkbookFormatErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "NativeWorkbookFormatError";
  }
}

export interface NativeWorkbookEnvelopeV1 {
  format: typeof NATIVE_WORKBOOK_FORMAT;
  version: typeof NATIVE_WORKBOOK_VERSION;
  document: WorkbookDocument;
}

interface NativeWorkbookEnvelopeV0 {
  format: typeof NATIVE_WORKBOOK_FORMAT;
  version: 0;
  workbook: WorkbookDocument;
}

export interface ParsedNativeWorkbook {
  envelope: NativeWorkbookEnvelopeV1;
  migratedFromVersion: number | null;
  document: WorkbookDocument;
  /** @deprecated Use document. */
  state: WorkbookDocument;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

function assertRecord(value: unknown, label: string): asserts value is Record<string, unknown> {
  if (!isRecord(value)) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      `${label} must be an object.`,
    );
  }
}

function isValidCellCoord(value: unknown): boolean {
  return isRecord(value)
    && Number.isInteger(value.row)
    && Number.isInteger(value.col)
    && (value.row as number) >= 0
    && (value.col as number) >= 0;
}

function validateCellHyperlink(value: unknown, label: string): void {
  assertRecord(value, label);
  if (
    (value.tooltip !== undefined && typeof value.tooltip !== "string")
    || (value.display !== undefined && typeof value.display !== "string")
  ) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      `${label} has invalid display metadata.`,
    );
  }
  if (value.kind === "external") {
    if (
      typeof value.target !== "string"
      || value.target.length === 0
      || /[\u0000-\u001f\u007f]/.test(value.target)
      || (value.location !== undefined && typeof value.location !== "string")
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `${label} has an invalid external target.`,
      );
    }
    return;
  }
  if (value.kind === "namedRange") {
    if (typeof value.name !== "string" || !isValidNamedRangeName(value.name)) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `${label} has an invalid named-range target.`,
      );
    }
    return;
  }
  if (value.kind === "range") {
    const range = value.range;
    if (
      typeof value.sheetId !== "string"
      || value.sheetId.length === 0
      || !isRecord(range)
      || !isValidCellCoord(range.start)
      || !isValidCellCoord(range.end)
      || (range.start as { row: number }).row > (range.end as { row: number }).row
      || (range.start as { col: number }).col > (range.end as { col: number }).col
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `${label} has an invalid worksheet-range target.`,
      );
    }
    return;
  }
  throw new NativeWorkbookFormatError(
    "invalid-document",
    `${label} has an unsupported target kind.`,
  );
}

function validateCellNote(value: unknown, label: string): void {
  if (
    !isRecord(value)
    || typeof value.author !== "string"
    || value.author.trim().length === 0
    || typeof value.text !== "string"
  ) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      `${label} must contain a non-empty author and plain text.`,
    );
  }
}

function validateCellCommentThread(value: unknown, label: string): void {
  if (!normalizeCellCommentThread(value)) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      `${label} contains invalid participants, replies, mentions, or timestamps.`,
    );
  }
}

const WORKSHEET_PROTECTION_PERMISSION_KEYS = [
  "selectLockedCells",
  "selectUnlockedCells",
  "formatCells",
  "formatColumns",
  "formatRows",
  "insertColumns",
  "insertRows",
  "insertHyperlinks",
  "deleteColumns",
  "deleteRows",
  "sort",
  "autoFilter",
  "pivotTables",
  "editObjects",
  "editScenarios",
] as const;

function validateProtectionVerifier(value: unknown, label: string): void {
  assertRecord(value, label);
  if (value.kind === "legacy") {
    if (typeof value.hash !== "string" || !/^[0-9A-F]{4}$/i.test(value.hash)) {
      throw new NativeWorkbookFormatError("invalid-document", `${label} is invalid.`);
    }
    return;
  }
  const validBase64 = (candidate: unknown): candidate is string => (
    typeof candidate === "string"
    && candidate.length > 0
    && candidate.length <= 4_096
    && candidate.length % 4 === 0
    && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(candidate)
  );
  if (
    value.kind !== "modern"
    || typeof value.algorithm !== "string"
    || value.algorithm.trim().length === 0
    || !validBase64(value.hashValue)
    || !validBase64(value.saltValue)
    || !Number.isSafeInteger(value.spinCount)
    || (value.spinCount as number) < 0
    || (value.spinCount as number) > 4_294_967_295
  ) {
    throw new NativeWorkbookFormatError("invalid-document", `${label} is invalid.`);
  }
}

function validateWorksheetProtection(
  value: unknown,
  label: string,
  rowLimit: number,
  columnLimit: number,
): void {
  assertRecord(value, label);
  assertRecord(value.permissions, `${label} permissions`);
  if (WORKSHEET_PROTECTION_PERMISSION_KEYS.some((key) => (
    typeof (value.permissions as Record<string, unknown>)[key] !== "boolean"
  ))) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      `${label} permissions must be booleans.`,
    );
  }
  if (value.verifier !== undefined) {
    validateProtectionVerifier(value.verifier, `${label} verifier`);
  }
  if (value.editableRanges === undefined) return;
  if (!Array.isArray(value.editableRanges) || value.editableRanges.length > 1_000) {
    throw new NativeWorkbookFormatError("invalid-document", `${label} has invalid editable ranges.`);
  }
  const names = new Set<string>();
  for (const [index, editableRange] of value.editableRanges.entries()) {
    assertRecord(editableRange, `${label} editable range ${index}`);
    if (
      typeof editableRange.name !== "string"
      || editableRange.name.trim() !== editableRange.name
      || editableRange.name.length === 0
      || editableRange.name.length > 255
    ) {
      throw new NativeWorkbookFormatError("invalid-document", `${label} has an invalid editable-range name.`);
    }
    const normalizedName = editableRange.name.normalize("NFC").toLowerCase();
    if (names.has(normalizedName)) {
      throw new NativeWorkbookFormatError("invalid-document", `${label} has duplicate editable-range names.`);
    }
    names.add(normalizedName);
    if (
      !Array.isArray(editableRange.ranges)
      || editableRange.ranges.length === 0
      || editableRange.ranges.length > 1_000
      || editableRange.ranges.some((range) => (
        !isRecord(range)
        || !isValidCellCoord(range.start)
        || !isValidCellCoord(range.end)
        || (range.start as { row: number }).row > (range.end as { row: number }).row
        || (range.start as { col: number }).col > (range.end as { col: number }).col
        || (range.end as { row: number }).row >= rowLimit
        || (range.end as { col: number }).col >= columnLimit
      ))
    ) {
      throw new NativeWorkbookFormatError("invalid-document", `${label} has invalid editable-range areas.`);
    }
    assertRecord(editableRange.access, `${label} editable range ${index} access`);
    if (editableRange.access.kind === "password") {
      validateProtectionVerifier(
        editableRange.access.verifier,
        `${label} editable range ${index} verifier`,
      );
    } else if (editableRange.access.kind !== "open") {
      throw new NativeWorkbookFormatError("invalid-document", `${label} has invalid editable-range access.`);
    }
  }
}

function validatePersistedState(value: unknown): asserts value is WorkbookDocument {
  assertRecord(value, "Workbook document");
  assertRecord(value.sheets, "Workbook sheets");
  if (!Array.isArray(value.sheetOrder) || value.sheetOrder.length === 0) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      "Workbook sheetOrder must contain at least one sheet id.",
    );
  }

  const sheetOrder = value.sheetOrder;
  const orderedIds = new Set<string>();
  for (const id of sheetOrder) {
    if (typeof id !== "string" || !id || orderedIds.has(id)) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        "Workbook sheetOrder contains an invalid or duplicate sheet id.",
      );
    }
    orderedIds.add(id);
  }

  const sheetIds = Object.keys(value.sheets);
  if (
    sheetIds.length !== orderedIds.size
    || sheetIds.some((id) => !orderedIds.has(id))
  ) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      "Workbook sheets and sheetOrder must contain the same sheet ids.",
    );
  }

  const documentConfig = isRecord(value.config) ? value.config : {};
  const defaultRows = typeof documentConfig.rows === "number"
    && Number.isFinite(documentConfig.rows)
    && documentConfig.rows >= 1
    ? Math.floor(documentConfig.rows)
    : DEFAULT_ROWS;
  const defaultCols = typeof documentConfig.cols === "number"
    && Number.isFinite(documentConfig.cols)
    && documentConfig.cols >= 1
    ? Math.floor(documentConfig.cols)
    : DEFAULT_COLS;

  for (const [sheetId, sheetValue] of Object.entries(value.sheets)) {
    assertRecord(sheetValue, `Worksheet ${sheetId}`);
    if (sheetValue.id !== sheetId || typeof sheetValue.name !== "string") {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has invalid identity metadata.`,
      );
    }
    if (
      sheetValue.visibility !== undefined
      && sheetValue.visibility !== "visible"
      && sheetValue.visibility !== "hidden"
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has invalid visibility metadata.`,
      );
    }
    if (
      sheetValue.showGridlines !== undefined
      && typeof sheetValue.showGridlines !== "boolean"
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has invalid gridline visibility metadata.`,
      );
    }
    if (
      sheetValue.tabColor !== undefined
      && (
        typeof sheetValue.tabColor !== "string"
        || normalizeDocumentColor(sheetValue.tabColor) === undefined
      )
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has invalid tab color metadata.`,
      );
    }
    assertRecord(sheetValue.cells, `Worksheet ${sheetId} cells`);
    for (const [cellKey, cellValue] of Object.entries(sheetValue.cells)) {
      assertRecord(cellValue, `Worksheet ${sheetId} cell ${cellKey}`);
      if (cellValue.hyperlink !== undefined) {
        validateCellHyperlink(
          cellValue.hyperlink,
          `Worksheet ${sheetId} cell ${cellKey} hyperlink`,
        );
        if (
          isRecord(cellValue.hyperlink)
          && cellValue.hyperlink.kind === "range"
          && !orderedIds.has(cellValue.hyperlink.sheetId as string)
        ) {
          throw new NativeWorkbookFormatError(
            "invalid-document",
            `Worksheet ${sheetId} cell ${cellKey} hyperlink targets a missing worksheet.`,
          );
        }
      }
      if (cellValue.note !== undefined) {
        validateCellNote(cellValue.note, `Worksheet ${sheetId} cell ${cellKey} note`);
      }
      if (cellValue.commentThread !== undefined) {
        validateCellCommentThread(
          cellValue.commentThread,
          `Worksheet ${sheetId} cell ${cellKey} comment thread`,
        );
      }
      if (
        isRecord(cellValue.format)
        && (
          (cellValue.format.locked !== undefined && typeof cellValue.format.locked !== "boolean")
          || (
            cellValue.format.hiddenFormula !== undefined
            && typeof cellValue.format.hiddenFormula !== "boolean"
          )
        )
      ) {
        throw new NativeWorkbookFormatError(
          "invalid-document",
          `Worksheet ${sheetId} cell ${cellKey} has invalid protection formatting.`,
        );
      }
    }
    assertRecord(sheetValue.columnWidths, `Worksheet ${sheetId} columnWidths`);
    assertRecord(sheetValue.rowHeights, `Worksheet ${sheetId} rowHeights`);
    for (const key of ["gridRows", "gridCols"] as const) {
      const size = sheetValue[key];
      if (size !== undefined && (
        typeof size !== "number"
        || !Number.isFinite(size)
        || size < 1
      )) {
        throw new NativeWorkbookFormatError(
          "invalid-document",
          `Worksheet ${sheetId} ${key} must be a positive number.`,
        );
      }
    }
    const rowLimit = typeof sheetValue.gridRows === "number"
      && Number.isFinite(sheetValue.gridRows)
      && sheetValue.gridRows >= 1
      ? Math.floor(sheetValue.gridRows)
      : defaultRows;
    const columnLimit = typeof sheetValue.gridCols === "number"
      && Number.isFinite(sheetValue.gridCols)
      && sheetValue.gridCols >= 1
      ? Math.floor(sheetValue.gridCols)
      : defaultCols;
    if (sheetValue.protection !== undefined) {
      validateWorksheetProtection(
        sheetValue.protection,
        `Worksheet ${sheetId} protection`,
        rowLimit,
        columnLimit,
      );
    }
    if (
      sheetValue.rowGroups !== undefined
      && !areWorksheetOutlineGroupsValid(sheetValue.rowGroups, rowLimit)
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has invalid row outline metadata.`,
      );
    }
    if (
      sheetValue.columnGroups !== undefined
      && !areWorksheetOutlineGroupsValid(sheetValue.columnGroups, columnLimit)
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has invalid column outline metadata.`,
      );
    }
    const rowGroupIds = new Set(
      Array.isArray(sheetValue.rowGroups)
        ? sheetValue.rowGroups.flatMap((group) => (
            isRecord(group) && typeof group.id === "string" ? [group.id] : []
          ))
        : [],
    );
    if (
      Array.isArray(sheetValue.columnGroups)
      && sheetValue.columnGroups.some((group) => (
        isRecord(group)
        && typeof group.id === "string"
        && rowGroupIds.has(group.id)
      ))
    ) {
      throw new NativeWorkbookFormatError(
        "invalid-document",
        `Worksheet ${sheetId} has duplicate outline group ids.`,
      );
    }
    if (sheetValue.borderEdges !== undefined) {
      assertRecord(sheetValue.borderEdges, `Worksheet ${sheetId} borderEdges`);
    }
    if (sheetValue.merges !== undefined) {
      assertRecord(sheetValue.merges, `Worksheet ${sheetId} merges`);
    }
  }

  if (sheetOrder.every((sheetId) => (
    (value.sheets as Record<string, Record<string, unknown>>)[sheetId]?.visibility === "hidden"
  ))) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      "Workbook must contain at least one visible worksheet.",
    );
  }

  for (const key of [
    "namedRanges",
    "tables",
    "pivotSources",
    "pivotTables",
    "sheetObjects",
  ] as const) {
    if (value[key] !== undefined) assertRecord(value[key], `Workbook ${key}`);
  }

  if (value.config !== undefined) {
    assertRecord(value.config, "Workbook config");
    for (const key of ["rows", "cols"] as const) {
      const size = value.config[key];
      if (size !== undefined && (
        typeof size !== "number"
        || !Number.isFinite(size)
        || size < 1
      )) {
        throw new NativeWorkbookFormatError(
          "invalid-document",
          `Workbook config.${key} must be a positive number.`,
        );
      }
    }
  }

  if (
    value.customColors !== undefined
    && (!Array.isArray(value.customColors)
      || value.customColors.some((color) => typeof color !== "string"))
  ) {
    throw new NativeWorkbookFormatError(
      "invalid-document",
      "Workbook customColors must be an array of strings.",
    );
  }
}

function migrateEnvelope(value: unknown): {
  envelope: NativeWorkbookEnvelopeV1;
  migratedFromVersion: number | null;
} {
  if (!isRecord(value) || value.format !== NATIVE_WORKBOOK_FORMAT) {
    throw new NativeWorkbookFormatError(
      "invalid-envelope",
      "This file is not an msheet workbook.",
    );
  }
  if (typeof value.version !== "number" || !Number.isInteger(value.version)) {
    throw new NativeWorkbookFormatError(
      "invalid-envelope",
      "The workbook format version is missing or invalid.",
    );
  }
  if (value.version > NATIVE_WORKBOOK_VERSION) {
    throw new NativeWorkbookFormatError(
      "unsupported-version",
      `This workbook uses unsupported format version ${value.version}.`,
    );
  }
  if (value.version < 0) {
    throw new NativeWorkbookFormatError(
      "unsupported-version",
      `This workbook uses unsupported format version ${value.version}.`,
    );
  }
  if (value.version === 0) {
    const legacy = value as unknown as NativeWorkbookEnvelopeV0;
    validatePersistedState(legacy.workbook);
    return {
      envelope: {
        format: NATIVE_WORKBOOK_FORMAT,
        version: NATIVE_WORKBOOK_VERSION,
        document: legacy.workbook,
      },
      migratedFromVersion: 0,
    };
  }

  validatePersistedState(value.document);
  return {
    envelope: value as unknown as NativeWorkbookEnvelopeV1,
    migratedFromVersion: null,
  };
}

export function createNativeWorkbookEnvelope(
  document: WorkbookDocument,
): NativeWorkbookEnvelopeV1 {
  validatePersistedState(document);
  return {
    format: NATIVE_WORKBOOK_FORMAT,
    version: NATIVE_WORKBOOK_VERSION,
    document,
  };
}

export function serializeNativeWorkbook(document: WorkbookDocument): string {
  return `${JSON.stringify(createNativeWorkbookEnvelope(document), null, 2)}\n`;
}

export function parseNativeWorkbook(text: string): ParsedNativeWorkbook {
  let value: unknown;
  try {
    value = JSON.parse(text);
  } catch {
    throw new NativeWorkbookFormatError(
      "invalid-json",
      "The workbook file does not contain valid JSON.",
    );
  }
  const migrated = migrateEnvelope(value);
  return {
    ...migrated,
    document: migrated.envelope.document,
    state: migrated.envelope.document,
  };
}
