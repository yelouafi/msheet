/** Shared name contract for live sheet creation/rename and document loading. */
export function isValidWorksheetName(value: unknown): value is string {
  return typeof value === "string" && value.trim().length > 0 && value.length <= 31
    && !/[\\/?:*\[\]\x00-\x1f]/.test(value) && !value.startsWith("'") && !value.endsWith("'");
}
