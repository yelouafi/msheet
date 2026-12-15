import {pivotNameKey} from "@msheet/core";
import type { CommandRejection } from "../command-rejection";

export function preparePivotName(name: string, sheetId: string, existing: readonly {readonly name: string; readonly sheetId: string}[]): CommandRejection | {readonly status: "prepared"; readonly name: string} {
  if (typeof name !== "string" || !name.trim()) return {status: "rejected", code: "invalidPivotName", message: "PivotTable names must be nonempty text."};
  const normalized = name.trim();
  if (existing.some(pivot => pivot.sheetId === sheetId && pivotNameKey(pivot.name) === pivotNameKey(normalized)))
    return {status: "rejected", code: "pivotNameConflict", message: "The PivotTable name is already in use."};
  return {status: "prepared", name: normalized};
}
