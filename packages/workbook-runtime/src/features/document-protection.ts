import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import type { WorksheetProtectionPermissions, WorksheetProtectionVerifier } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";

function verifier(input: unknown): WorksheetProtectionVerifier {
  const value = record(input, ["kind", "hash", "algorithm", "hashValue", "saltValue", "spinCount"]);
  if (value.kind === "legacy") {
    record(value, ["kind", "hash"]);
    if (typeof value.hash !== "string" || !/^[0-9A-Fa-f]{4}$/.test(value.hash)) throw new TypeError("Invalid legacy protection verifier.");
    return {kind: "legacy", hash: value.hash};
  }
  record(value, ["kind", "algorithm", "hashValue", "saltValue", "spinCount"]);
  const base64 = (input: unknown): input is string => typeof input === "string" && input.length > 0 && input.length <= 4096
    && input.length % 4 === 0 && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(input);
  if (value.kind !== "modern" || typeof value.algorithm !== "string" || !value.algorithm.trim()
    || !base64(value.hashValue) || !base64(value.saltValue) || typeof value.spinCount !== "number"
    || !Number.isSafeInteger(value.spinCount) || value.spinCount < 0 || value.spinCount > 4294967295) throw new TypeError("Invalid modern protection verifier.");
  return {kind: "modern", algorithm: value.algorithm, hashValue: value.hashValue, saltValue: value.saltValue, spinCount: value.spinCount};
}

/** Loading must never silently remove a verifier or turn malformed access policy
 * into an open editable range. Verifier metadata is preserved, not executed. */
export function decodeDocumentProtection(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid protection grid.");
  const value = record(input, ["permissions", "verifier", "editableRanges"]);
  const keys = Object.keys(DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS) as (keyof WorksheetProtectionPermissions)[];
  const source = record(value.permissions, keys), permissions = {} as WorksheetProtectionPermissions;
  for (const key of keys) {
    if (typeof source[key] !== "boolean") throw new TypeError("Invalid protection permission.");
    permissions[key] = source[key];
  }
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected editable-range list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid editable-range list entry.");
      result.push(field.value);
    }
    return result;
  };
  const coord = (input: unknown) => {
    const value = record(input, ["row", "col"]);
    if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= grid.rows
      || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= grid.cols) throw new TypeError("Invalid editable-range coordinate.");
    return {row: value.row, col: value.col};
  };
  const names = new Set<string>();
  const editableRanges = value.editableRanges === undefined ? undefined : list(value.editableRanges).map(input => {
    const value = record(input, ["name", "ranges", "access"]);
    if (typeof value.name !== "string" || !value.name.trim() || value.name.length > 255) throw new TypeError("Invalid editable-range name.");
    const key = value.name.trim().normalize("NFC").toLowerCase();
    if (names.has(key)) throw new TypeError("Duplicate editable-range name.");
    names.add(key);
    const ranges = list(value.ranges).map(input => {
      const value = record(input, ["start", "end"]);
      return {start: coord(value.start), end: coord(value.end)};
    });
    if (!ranges.length) throw new TypeError("Editable range requires coverage.");
    const access = record(value.access, ["kind", "verifier"]);
    if (access.kind === "open") {
      record(access, ["kind"]);
      return {name: value.name, ranges, access: {kind: "open" as const}};
    }
    if (access.kind !== "password") throw new TypeError("Invalid editable-range access.");
    return {name: value.name, ranges, access: {kind: "password" as const, verifier: verifier(access.verifier)}};
  });
  return ownData({permissions, ...(value.verifier === undefined ? {} : {verifier: verifier(value.verifier)}),
    ...(editableRanges === undefined ? {} : {editableRanges})});
}
