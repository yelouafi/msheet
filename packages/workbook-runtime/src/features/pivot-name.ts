import type { CommandRejection } from "../command-rejection";

export function preparePivotName(name: string, existingNames: readonly string[]): CommandRejection | {readonly status: "prepared"; readonly name: string} {
  if (typeof name !== "string" || !name.trim()) return {status: "rejected", code: "invalidPivotName", message: "PivotTable names must be nonempty text."};
  const normalized = name.trim();
  if (existingNames.some(existing => existing.toUpperCase() === normalized.toUpperCase()))
    return {status: "rejected", code: "pivotNameConflict", message: "The PivotTable name is already in use."};
  return {status: "prepared", name: normalized};
}
