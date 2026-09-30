/** Defining a previously unresolved name can change workbook meaning. Reserve
 * auxiliary-name spellings wherever they occur in the owned document, including
 * literal reference text and metadata. Returned spellings are case-insensitive.
 * This scans for collisions only; it never rewrites text or interprets formulas. */
export function collectRuntimeXlsxAuxiliaryNames(document: unknown): Set<string> {
  const result = new Set<string>();
  function visit(value: unknown): void {
    if (typeof value === "string") {
      for (const match of value.matchAll(/_msheet_(?:global|link|list)_\d+/gi)) result.add(match[0].toLowerCase());
    } else if (value && typeof value === "object") {
      for (const child of Object.values(value)) visit(child);
    }
  }
  visit(document);
  return result;
}
