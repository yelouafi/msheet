import type {
  XlsxCoreEditableRange,
  XlsxCoreHeaderFooter,
  XlsxCoreHeaderFooterField,
  XlsxCoreHeaderFooterSections,
  XlsxCoreMergeRecord,
  XlsxCorePrintMargins,
  XlsxCorePrintPaperSize,
  XlsxCorePrintScaling,
  XlsxCorePrintSettingsRecord,
  XlsxCorePrintTitleRange,
  XlsxCoreProtectionPermissions,
  XlsxCoreProtectionRecord,
  XlsxCoreProtectionVerifier,
} from "./xlsx-core-records";

const MIN_PAPER_MM = 25;
const MAX_PAPER_MM = 2_000;
const MAX_MARGIN_MM = 250;
const MAX_HEADER_FOOTER_TEXT_LENGTH = 500;

export const DEFAULT_XLSX_PRINT_SETTINGS: XlsxCorePrintSettingsRecord = Object.freeze({
  orientation: "portrait",
  paperSize: Object.freeze({ kind: "preset", id: "a4" }),
  margins: Object.freeze({ kind: "preset", id: "normal" }),
  scaling: Object.freeze({ kind: "actual" }),
  printGridlines: false,
  printHeadings: false,
});

function clampFinite(value: number, minimum: number, maximum: number): number {
  if (!Number.isFinite(value)) return minimum;
  return Math.min(maximum, Math.max(minimum, value));
}

function normalizePaperSize(
  paperSize: XlsxCorePrintPaperSize | undefined,
): XlsxCorePrintPaperSize {
  if (!paperSize || paperSize.kind === "preset") {
    return { kind: "preset", id: paperSize?.id ?? "a4" };
  }
  return {
    kind: "custom",
    widthMm: clampFinite(paperSize.widthMm, MIN_PAPER_MM, MAX_PAPER_MM),
    heightMm: clampFinite(paperSize.heightMm, MIN_PAPER_MM, MAX_PAPER_MM),
  };
}

function normalizeMargins(margins: XlsxCorePrintMargins | undefined): XlsxCorePrintMargins {
  if (!margins || margins.kind === "preset") {
    return { kind: "preset", id: margins?.id ?? "normal" };
  }
  return {
    kind: "custom",
    topMm: clampFinite(margins.topMm, 0, MAX_MARGIN_MM),
    rightMm: clampFinite(margins.rightMm, 0, MAX_MARGIN_MM),
    bottomMm: clampFinite(margins.bottomMm, 0, MAX_MARGIN_MM),
    leftMm: clampFinite(margins.leftMm, 0, MAX_MARGIN_MM),
  };
}

function normalizeScaling(
  scaling: XlsxCorePrintScaling | undefined,
): XlsxCorePrintScaling {
  if (!scaling) return { kind: "actual" };
  if (scaling.kind !== "percentage") return { kind: scaling.kind };
  return {
    kind: "percentage",
    percentage: Math.round(clampFinite(scaling.percentage, 10, 400)),
  };
}

function normalizePrintCoord(value: number, limit: number | undefined): number | null {
  if (!Number.isFinite(value)) return null;
  const normalized = Math.max(0, Math.floor(value));
  return limit === undefined
    ? normalized
    : Math.min(normalized, Math.max(0, limit - 1));
}

function normalizeRange(
  range: XlsxCoreMergeRecord,
  limits: { rows?: number; cols?: number },
): XlsxCoreMergeRecord | null {
  const startRow = normalizePrintCoord(range?.start?.row, limits.rows);
  const startCol = normalizePrintCoord(range?.start?.col, limits.cols);
  const endRow = normalizePrintCoord(range?.end?.row, limits.rows);
  const endCol = normalizePrintCoord(range?.end?.col, limits.cols);
  if (startRow === null || startCol === null || endRow === null || endCol === null) {
    return null;
  }
  return {
    start: { row: Math.min(startRow, endRow), col: Math.min(startCol, endCol) },
    end: { row: Math.max(startRow, endRow), col: Math.max(startCol, endCol) },
  };
}

function normalizePrintArea(
  printArea: readonly XlsxCoreMergeRecord[] | undefined,
  limits: { rows?: number; cols?: number },
): XlsxCoreMergeRecord[] | undefined {
  if (!Array.isArray(printArea)) return undefined;
  const result: XlsxCoreMergeRecord[] = [];
  const seen = new Set<string>();
  for (const range of printArea) {
    const normalized = normalizeRange(range, limits);
    if (!normalized) continue;
    const key = `${normalized.start.row},${normalized.start.col}:${normalized.end.row},${normalized.end.col}`;
    if (seen.has(key)) continue;
    seen.add(key);
    result.push(normalized);
  }
  return result.length > 0 ? result : undefined;
}

function normalizeManualBreaks(
  breaks: readonly number[] | undefined,
  limit: number | undefined,
): number[] | undefined {
  if (!Array.isArray(breaks)) return undefined;
  const normalized = new Set<number>();
  for (const value of breaks) {
    if (!Number.isFinite(value)) continue;
    const index = Math.floor(value);
    if (index <= 0 || (limit !== undefined && index >= limit)) continue;
    normalized.add(index);
  }
  const sorted = [...normalized].sort((left, right) => left - right);
  return sorted.length > 0 ? sorted : undefined;
}

function normalizeTitleRange(
  range: XlsxCorePrintTitleRange | undefined,
  limit: number | undefined,
): XlsxCorePrintTitleRange | undefined {
  if (!range) return undefined;
  const start = normalizePrintCoord(range.start, limit);
  const end = normalizePrintCoord(range.end, limit);
  if (start === null || end === null) return undefined;
  return { start: Math.min(start, end), end: Math.max(start, end) };
}

function normalizeHeaderFooterField(
  field: XlsxCoreHeaderFooterField | undefined,
): XlsxCoreHeaderFooterField | undefined {
  if (!field || typeof field !== "object") return undefined;
  if (field.kind === "text") {
    return {
      kind: "text",
      text: typeof field.text === "string"
        ? field.text.slice(0, MAX_HEADER_FOOTER_TEXT_LENGTH)
        : "",
    };
  }
  return { kind: field.kind };
}

function normalizeHeaderFooterSections(
  sections: XlsxCoreHeaderFooterSections | undefined,
): XlsxCoreHeaderFooterSections | undefined {
  if (!sections || typeof sections !== "object") return undefined;
  const left = normalizeHeaderFooterField(sections.left);
  const center = normalizeHeaderFooterField(sections.center);
  const right = normalizeHeaderFooterField(sections.right);
  return left || center || right
    ? {
        ...(left ? { left } : {}),
        ...(center ? { center } : {}),
        ...(right ? { right } : {}),
      }
    : undefined;
}

function normalizeHeaderFooter(
  headerFooter: XlsxCoreHeaderFooter | undefined,
): XlsxCoreHeaderFooter | undefined {
  if (!headerFooter || typeof headerFooter !== "object") return undefined;
  const header = normalizeHeaderFooterSections(headerFooter.header);
  const footer = normalizeHeaderFooterSections(headerFooter.footer);
  return header || footer
    ? { ...(header ? { header } : {}), ...(footer ? { footer } : {}) }
    : undefined;
}

export function normalizeXlsxPrintSettings(
  settings: Partial<XlsxCorePrintSettingsRecord> | undefined,
  limits: { rows?: number; cols?: number } = {},
): XlsxCorePrintSettingsRecord {
  const printArea = normalizePrintArea(settings?.printArea, limits);
  const manualRowBreaks = normalizeManualBreaks(settings?.manualRowBreaks, limits.rows);
  const manualColumnBreaks = normalizeManualBreaks(
    settings?.manualColumnBreaks,
    limits.cols,
  );
  const repeatRows = normalizeTitleRange(settings?.repeatRows, limits.rows);
  const repeatColumns = normalizeTitleRange(settings?.repeatColumns, limits.cols);
  const headerFooter = normalizeHeaderFooter(settings?.headerFooter);
  return {
    orientation: settings?.orientation === "landscape" ? "landscape" : "portrait",
    paperSize: normalizePaperSize(settings?.paperSize),
    margins: normalizeMargins(settings?.margins),
    scaling: normalizeScaling(settings?.scaling),
    printGridlines: settings?.printGridlines === true,
    printHeadings: settings?.printHeadings === true,
    ...(printArea ? { printArea } : {}),
    ...(manualRowBreaks ? { manualRowBreaks } : {}),
    ...(manualColumnBreaks ? { manualColumnBreaks } : {}),
    ...(repeatRows ? { repeatRows } : {}),
    ...(repeatColumns ? { repeatColumns } : {}),
    ...(headerFooter ? { headerFooter } : {}),
  };
}

export const DEFAULT_XLSX_PROTECTION_PERMISSIONS: XlsxCoreProtectionPermissions =
  Object.freeze({
    selectLockedCells: true,
    selectUnlockedCells: true,
    formatCells: false,
    formatColumns: false,
    formatRows: false,
    insertColumns: false,
    insertRows: false,
    insertHyperlinks: false,
    deleteColumns: false,
    deleteRows: false,
    sort: false,
    autoFilter: false,
    pivotTables: false,
    editObjects: false,
    editScenarios: false,
  });

const PROTECTION_PERMISSION_KEYS = Object.keys(
  DEFAULT_XLSX_PROTECTION_PERMISSIONS,
) as Array<keyof XlsxCoreProtectionPermissions>;

function isBase64(value: string): boolean {
  return value.length > 0
    && value.length <= 4_096
    && value.length % 4 === 0
    && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value);
}

function normalizeProtectionVerifier(
  verifier: XlsxCoreProtectionVerifier | undefined,
): XlsxCoreProtectionVerifier | undefined {
  if (!verifier || typeof verifier !== "object") return undefined;
  if (verifier.kind === "legacy") {
    const hash = typeof verifier.hash === "string" ? verifier.hash.trim().toUpperCase() : "";
    return /^[0-9A-F]{4}$/.test(hash) ? { kind: "legacy", hash } : undefined;
  }
  const algorithm = typeof verifier.algorithm === "string" ? verifier.algorithm.trim() : "";
  const hashValue = typeof verifier.hashValue === "string" ? verifier.hashValue.trim() : "";
  const saltValue = typeof verifier.saltValue === "string" ? verifier.saltValue.trim() : "";
  const { spinCount } = verifier;
  if (
    !algorithm
    || !isBase64(hashValue)
    || !isBase64(saltValue)
    || !Number.isSafeInteger(spinCount)
    || spinCount < 0
    || spinCount > 4_294_967_295
  ) return undefined;
  return { kind: "modern", algorithm, hashValue, saltValue, spinCount };
}

function normalizeEditableRanges(
  ranges: readonly XlsxCoreEditableRange[] | undefined,
  limits: { rows?: number; cols?: number },
): XlsxCoreEditableRange[] | undefined {
  if (!Array.isArray(ranges)) return undefined;
  const result: XlsxCoreEditableRange[] = [];
  const names = new Set<string>();
  for (const candidate of ranges) {
    const name = typeof candidate?.name === "string" ? candidate.name.trim().slice(0, 255) : "";
    const normalizedName = name.normalize("NFC").toLowerCase();
    if (!name || names.has(normalizedName) || !Array.isArray(candidate.ranges)) continue;
    const normalizedRanges = normalizePrintArea(candidate.ranges, limits);
    if (!normalizedRanges) continue;
    const access = candidate.access?.kind === "password"
      ? normalizeProtectionVerifier(candidate.access.verifier)
      : undefined;
    if (candidate.access?.kind === "password" && !access) continue;
    names.add(normalizedName);
    result.push({
      name,
      ranges: normalizedRanges,
      access: access ? { kind: "password", verifier: access } : { kind: "open" },
    });
  }
  return result.length > 0 ? result : undefined;
}

export function normalizeXlsxProtection(
  protection: Partial<XlsxCoreProtectionRecord> | undefined,
  limits: { rows?: number; cols?: number } = {},
): XlsxCoreProtectionRecord | undefined {
  if (!protection || typeof protection !== "object") return undefined;
  const permissions = { ...DEFAULT_XLSX_PROTECTION_PERMISSIONS };
  for (const key of PROTECTION_PERMISSION_KEYS) {
    if (typeof protection.permissions?.[key] === "boolean") {
      permissions[key] = protection.permissions[key];
    }
  }
  const verifier = normalizeProtectionVerifier(protection.verifier);
  const editableRanges = normalizeEditableRanges(protection.editableRanges, limits);
  return {
    permissions,
    ...(verifier ? { verifier } : {}),
    ...(editableRanges ? { editableRanges } : {}),
  };
}
