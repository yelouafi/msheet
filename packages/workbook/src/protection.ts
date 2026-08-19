import type {
  SelectionRange,
  WorksheetEditableRange,
  WorksheetProtection,
  WorksheetProtectionPermissions,
  WorksheetProtectionVerifier,
} from "@msheet/core/types";

export const DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS: WorksheetProtectionPermissions =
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

const PERMISSION_KEYS = Object.keys(
  DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
) as Array<keyof WorksheetProtectionPermissions>;

function isBase64(value: string): boolean {
  return value.length > 0
    && value.length <= 4_096
    && value.length % 4 === 0
    && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value);
}

function normalizeCoord(value: number, limit: number | undefined): number | null {
  if (!Number.isFinite(value)) return null;
  const normalized = Math.floor(value);
  if (normalized < 0 || (limit !== undefined && normalized >= limit)) return null;
  return normalized;
}

function normalizeRange(
  range: SelectionRange,
  limits: { rows?: number; cols?: number },
): SelectionRange | null {
  const startRow = normalizeCoord(range?.start?.row, limits.rows);
  const startCol = normalizeCoord(range?.start?.col, limits.cols);
  const endRow = normalizeCoord(range?.end?.row, limits.rows);
  const endCol = normalizeCoord(range?.end?.col, limits.cols);
  if (startRow === null || startCol === null || endRow === null || endCol === null) {
    return null;
  }
  return {
    start: { row: Math.min(startRow, endRow), col: Math.min(startCol, endCol) },
    end: { row: Math.max(startRow, endRow), col: Math.max(startCol, endCol) },
  };
}

function normalizeVerifier(
  verifier: WorksheetProtectionVerifier | undefined,
): WorksheetProtectionVerifier | undefined {
  if (!verifier || typeof verifier !== "object") return undefined;
  if (verifier.kind === "legacy") {
    const hash = typeof verifier.hash === "string" ? verifier.hash.trim().toUpperCase() : "";
    return /^[0-9A-F]{4}$/.test(hash) ? { kind: "legacy", hash } : undefined;
  }
  if (verifier.kind !== "modern") return undefined;
  const algorithm = typeof verifier.algorithm === "string" ? verifier.algorithm.trim() : "";
  const hashValue = typeof verifier.hashValue === "string" ? verifier.hashValue.trim() : "";
  const saltValue = typeof verifier.saltValue === "string" ? verifier.saltValue.trim() : "";
  const spinCount = verifier.spinCount;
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
  ranges: WorksheetEditableRange[] | undefined,
  limits: { rows?: number; cols?: number },
): WorksheetEditableRange[] | undefined {
  if (!Array.isArray(ranges)) return undefined;
  const result: WorksheetEditableRange[] = [];
  const names = new Set<string>();
  for (const candidate of ranges) {
    const name = typeof candidate?.name === "string" ? candidate.name.trim().slice(0, 255) : "";
    const normalizedName = name.normalize("NFC").toLowerCase();
    if (!name || names.has(normalizedName) || !Array.isArray(candidate.ranges)) continue;
    const seenRanges = new Set<string>();
    const normalizedRanges = candidate.ranges.flatMap((range) => {
      const normalized = normalizeRange(range, limits);
      if (!normalized) return [];
      const key = `${normalized.start.row},${normalized.start.col}:${normalized.end.row},${normalized.end.col}`;
      if (seenRanges.has(key)) return [];
      seenRanges.add(key);
      return [normalized];
    });
    if (normalizedRanges.length === 0) continue;
    const access = candidate.access?.kind === "password"
      ? normalizeVerifier(candidate.access.verifier)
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

export function normalizeWorksheetProtection(
  protection: Partial<WorksheetProtection> | undefined,
  limits: { rows?: number; cols?: number } = {},
): WorksheetProtection | undefined {
  if (!protection || typeof protection !== "object") return undefined;
  const sourcePermissions = protection.permissions;
  const permissions = { ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS };
  for (const key of PERMISSION_KEYS) {
    if (typeof sourcePermissions?.[key] === "boolean") permissions[key] = sourcePermissions[key];
  }
  const verifier = normalizeVerifier(protection.verifier);
  const editableRanges = normalizeEditableRanges(protection.editableRanges, limits);
  return {
    permissions,
    ...(verifier ? { verifier } : {}),
    ...(editableRanges ? { editableRanges } : {}),
  };
}

export function cloneWorksheetProtection(
  protection: WorksheetProtection | undefined,
): WorksheetProtection | undefined {
  return normalizeWorksheetProtection(protection);
}

export type {
  WorksheetEditableRange,
  WorksheetEditableRangeAccess,
  WorksheetProtection,
  WorksheetProtectionPermissions,
  WorksheetProtectionVerifier,
} from "@msheet/core/types";
