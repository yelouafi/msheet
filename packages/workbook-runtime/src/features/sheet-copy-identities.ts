import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { WorkbookIdentityCounters } from "../model/identity-counters";

type Cursors = WorkbookIdentityCounters;
const namespaces = {
  sheets: {prefix: "sheet-", cursor: "nextSheet"},
  tables: {prefix: "table-", cursor: "nextTable"},
  columns: {prefix: "column-", cursor: "nextTableColumn"},
  rules: {prefix: "rule-", cursor: "nextRule"},
  objects: {prefix: "object-", cursor: "nextObject"},
  outlines: {prefix: "outline-", cursor: "nextObject"},
  pivots: {prefix: "pivot-", cursor: "nextPivot"},
  pivotSources: {prefix: "pivot-source-", cursor: "nextPivot"},
  pivotFields: {prefix: "pivot-field-", cursor: "nextPivotField"},
} as const satisfies Record<string, {prefix: string; cursor: keyof Cursors}>;
export type SheetCopyIdentityKind = keyof typeof namespaces;
export type SheetCopyIdentityCatalog = Readonly<Record<SheetCopyIdentityKind, readonly string[]>>;
export type SheetCopyIdentityMap = Readonly<Record<SheetCopyIdentityKind, Readonly<Record<string, string>>>>;

/** Reserve privately from validated owner catalogs. Root composition decides which
 * sources follow the copied sheet; this feature has no workbook mutation access.
 * Existing and retained owners must both be included in the occupied catalog. */
export function prepareSheetCopyIdentities(cursors: Readonly<Cursors>, copied: SheetCopyIdentityCatalog,
  occupied: SheetCopyIdentityCatalog, budget: CalculationBudget): Immutable<{identities: Cursors; mapping: SheetCopyIdentityMap}> {
  const identities = {...cursors};
  const mapping = Object.create(null) as Record<SheetCopyIdentityKind, Record<string, string>>;
  for (const kind of Object.keys(namespaces) as SheetCopyIdentityKind[]) {
    const {cursor, prefix} = namespaces[kind];
    if (!Number.isSafeInteger(identities[cursor]) || identities[cursor] < 1) throw new TypeError("Invalid sheet copy identity cursor.");
    const existing = new Set<string>();
    for (const id of occupied[kind]) {
      budget.charge("maxExpressionSteps", 1);
      if (typeof id !== "string" || !id) throw new TypeError("Invalid occupied sheet copy identity.");
      budget.charge("maxMaterializedCells", 1);
      existing.add(id);
    }
    const remapped: Record<string, string> = Object.create(null);
    mapping[kind] = remapped;
    for (const id of copied[kind]) {
      budget.charge("maxExpressionSteps", 1);
      if (typeof id !== "string" || !existing.has(id) || Object.hasOwn(remapped, id)) throw new TypeError("Invalid copied owner identity.");
      const next = identities[cursor];
      if (!Number.isSafeInteger(next + 1)) throw new RangeError("Sheet copy identity space exhausted.");
      const target = `${prefix}${next}`;
      if (existing.has(target)) throw new TypeError("Sheet copy allocator collides with an existing owner.");
      budget.charge("maxMaterializedCells", 1);
      remapped[id] = target;
      identities[cursor]++;
    }
  }
  return ownData({identities, mapping});
}
