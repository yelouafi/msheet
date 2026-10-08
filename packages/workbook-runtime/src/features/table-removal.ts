import type { CommandRejection } from "../command-rejection";
import type { CalculationBudget } from "../model/calculation-limits";

/** Decide ownership constraints before any reference rewrite. A surviving
 * Pivot or slicer must never acquire a dangling source by table deletion. */
export function prepareTableRemoval(input: {
  readonly ids: readonly string[];
  readonly tables: Readonly<Record<string, {readonly id: string}>>;
  readonly sources: readonly ({readonly id: string; readonly kind: "range" | "region"} | {readonly id: string; readonly kind: "table"; readonly tableId: string})[];
  readonly referencedSourceIds: readonly string[];
}, budget: CalculationBudget): {status: "prepared"; tableIds: readonly string[]; sourceIds: readonly string[]} | CommandRejection {
  if (!Array.isArray(input.ids) || input.ids.some(id => typeof id !== "string" || !id.length))
    return {status: "rejected", code: "invalidTableDeletion", message: "Expected table IDs."};
  const ids = new Set(input.ids);
  for (const id of ids) {
    budget.charge("maxCellReads", 1);
    if (!Object.hasOwn(input.tables, id)) return {status: "rejected", code: "missingTable", message: "The table does not exist."};
  }
  const sources = new Set<string>();
  for (const source of input.sources) {
    budget.charge("maxCellReads", 1);
    if (source.kind === "table" && ids.has(source.tableId)) sources.add(source.id);
  }
  if (input.referencedSourceIds.some(id => sources.has(id))) return {status: "rejected", code: "pivotSourceInUse", message: "A PivotTable or slicer still uses this table."};
  return {status: "prepared", tableIds: [...ids], sourceIds: [...sources]};
}
