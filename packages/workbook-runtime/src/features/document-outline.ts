import type { WorksheetOutlineGroup } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";

/** Preserve durable order/collapse state after validating a laminar interval
 * family. A sorted private sweep checks nesting without quadratic pair scans. */
export function decodeDocumentOutline(input: unknown, count: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(count) || count < 1 || !Array.isArray(input)) throw new TypeError("Invalid document outline collection or axis.");
  budget.charge("maxMaterializedCells", input.length);
  const groups: WorksheetOutlineGroup[] = [], ids = new Set<string>();
  for (let index = 0; index < input.length; index++) {
    budget.charge("maxDependencyEdges", 1);
    const item = Object.getOwnPropertyDescriptor(input, String(index));
    if (!item || !("value" in item)) throw new TypeError("Document outlines require plain entries.");
    const group = readDocumentRecord(item.value, ["id", "start", "end", "collapsed"]);
    if (typeof group.id !== "string" || !group.id.length || ids.has(group.id)
      || ![group.start, group.end].every(value => typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && value < count)
      || (group.start as number) > (group.end as number) || typeof group.collapsed !== "boolean") throw new TypeError("Invalid document outline group.");
    ids.add(group.id);
    groups.push({id: group.id, start: group.start as number, end: group.end as number, collapsed: group.collapsed});
  }
  assertLaminarOutline(groups, budget);
  return ownData(groups);
}

/** Validate one interval family and return canonical order without changing the
 * caller's durable order. Bounds and identity validation belong to the decoder. */
export function assertLaminarOutline<T extends {readonly start: number; readonly end: number}>(groups: readonly T[], budget: CalculationBudget): T[] {
  const ordered = [...groups].sort((left, right) => {
    budget.charge("maxDependencyEdges", 1);
    return left.start - right.start || right.end - left.end;
  });
  const stack: T[] = [];
  for (const group of ordered) {
    while (stack.length) {
      budget.charge("maxDependencyEdges", 1);
      const parent = stack[stack.length - 1];
      if (parent.end < group.start) {stack.pop(); continue;}
      if (parent.end < group.end || parent.start === group.start && parent.end === group.end) {
        throw new TypeError("Document outline groups overlap without strict nesting.");
      }
      break;
    }
    stack.push(group);
  }
  return ordered;
}
