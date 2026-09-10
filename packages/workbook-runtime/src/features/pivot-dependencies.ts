import type { CalculationRangeRead } from "../model/calculation-dependencies";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";

interface FormulaProvider {
  readonly id: string;
  /** A formula owns its anchor and any current spill footprint. */
  readonly output: CalculationRangeRead;
  /** Actual value and occupancy reads; authored-input reads do not depend on
   * the calculation or generated value at the referenced coordinate. */
  readonly reads: readonly CalculationRangeRead[];
}
interface PivotProvider {
  /** Lower priority wins only when dependencies permit either order. */
  readonly priority?: number;
  readonly id: string;
  readonly source: CalculationRangeRead | null;
  readonly output: CalculationRangeRead | null;
}
type Provider = {readonly kind: "formula"; readonly formula: FormulaProvider}
  | {readonly kind: "pivot"; readonly pivot: PivotProvider};

/** Find Pivot dependencies through the observed formula graph, including
 * spilled values and blank positions inside generated regions. This plan is
 * tied to the supplied reads/regions: root orchestration must revalidate it
 * after calculation changes dynamic reads or generated extents. */
export function preparePivotDependencyOrder(input: {
  readonly formulas: readonly FormulaProvider[];
  readonly pivots: readonly PivotProvider[];
  readonly budget: CalculationBudget;
}) {
  type Entry = {range: CalculationRangeRead; provider: Provider; maxBottom: number};
  const sheets = new Map<string, Entry[]>();
  const add = (range: CalculationRangeRead, provider: Provider) => {
    input.budget.charge("maxDependencyEdges", 1);
    const sheet = range.sheet.toUpperCase();
    const entries = sheets.get(sheet) ?? [];
    entries.push({range, provider, maxBottom: range.bottom}); sheets.set(sheet, entries);
  };
  const formulaIds = new Set<string>();
  for (const formula of input.formulas) {
    if (formulaIds.has(formula.id)) throw new TypeError("Duplicate formula dependency identity.");
    formulaIds.add(formula.id); add(formula.output, {kind: "formula", formula});
  }
  input.budget.charge("maxMaterializedCells", input.pivots.length);
  const priorities = new Map(input.pivots.map(pivot => {
    if (pivot.priority !== undefined && (!Number.isSafeInteger(pivot.priority) || pivot.priority < 0))
      throw new TypeError("Pivot ordering priority must be a nonnegative safe integer.");
    return [pivot.id, pivot.priority ?? 0];
  }));
  const compareIds = (left: string, right: string) => {
    input.budget.charge("maxExpressionSteps", left.length + right.length + 1);
    return priorities.get(left)! - priorities.get(right)! || (left < right ? -1 : left > right ? 1 : 0);
  };
  const ids = new Set<string>();
  for (const pivot of input.pivots) {
    input.budget.charge("maxDependencyEdges", 1);
    if (ids.has(pivot.id)) throw new TypeError("Duplicate Pivot dependency identity.");
    ids.add(pivot.id);
    if (pivot.output) add(pivot.output, {kind: "pivot", pivot});
  }
  for (const entries of sheets.values()) {
    entries.sort((a, b) => a.range.top - b.range.top);
    let bottom = -1;
    for (const entry of entries) {bottom = Math.max(bottom, entry.range.bottom); entry.maxBottom = bottom;}
  }
  function* providers(read: CalculationRangeRead): Generator<Provider> {
    input.budget.charge("maxDependencyEdges", 1);
    const entries = sheets.get(read.sheet.toUpperCase()) ?? [];
    let low = 0, high = entries.length;
    while (low < high) {const mid = Math.floor((low + high) / 2); if (entries[mid].range.top <= read.bottom) low = mid + 1; else high = mid;}
    for (let i = low - 1; i >= 0 && entries[i].maxBottom >= read.top; i--) {
      input.budget.charge("maxDependencyEdges", 1);
      const {range, provider} = entries[i];
      if (range.bottom >= read.top && range.left <= read.right && range.right >= read.left) {
        yield provider;
      }
    }
  }
  const dependencies = new Map<string, readonly string[]>();
  for (const pivot of input.pivots) {
    const upstream = new Set<string>(), visited = new Set<string>();
    const pending: CalculationRangeRead[] = pivot.source ? [pivot.source] : [];
    while (pending.length) {
      for (const provider of providers(pending.pop()!)) {
        if (provider.kind === "pivot") upstream.add(provider.pivot.id);
        else if (!visited.has(provider.formula.id)) {
          visited.add(provider.formula.id);
          for (const read of provider.formula.reads) {
            input.budget.charge("maxDependencyEdges", 1);
            pending.push(read);
          }
        }
      }
    }
    dependencies.set(pivot.id, [...upstream].sort(compareIds));
  }
  // Independent acyclic work may repair a dynamic cycle or invalid source in
  // another group. Preserve that ready work even when the complete graph fails.
  const degree = new Map([...dependencies].map(([id, reads]) => [id, reads.length]));
  const consumers = new Map<string, string[]>();
  for (const [id, reads] of dependencies) for (const upstream of reads) {
    const values = consumers.get(upstream) ?? []; values.push(id); consumers.set(upstream, values);
  }
  for (const values of consumers.values()) values.sort(compareIds);
  const readyOrder = [...ids].sort(compareIds).filter(id => degree.get(id) === 0);
  for (let head = 0; head < readyOrder.length; head++) {
    input.budget.charge("maxDependencyEdges", 1);
    for (const consumer of consumers.get(readyOrder[head]) ?? []) {
      const remaining = degree.get(consumer)! - 1; degree.set(consumer, remaining);
      if (remaining === 0) readyOrder.push(consumer);
    }
  }
  // Explicit postorder stack preserves long-chain safety and returns a concrete
  // cycle, without treating unrelated formula-only cycles as Pivot cycles.
  const done = new Set<string>(), active = new Map<string, number>(), order: string[] = [];
  for (const id of [...ids].sort(compareIds)) {
    if (done.has(id)) continue;
    const stack = [{id, next: 0}]; active.set(id, 0);
    while (stack.length) {
      const frame = stack[stack.length - 1], reads = dependencies.get(frame.id)!;
      if (frame.next === reads.length) {
        order.push(frame.id); done.add(frame.id); active.delete(frame.id); stack.pop(); continue;
      }
      const target = reads[frame.next++];
      const cycleStart = active.get(target);
      if (cycleStart !== undefined) return ownData({status: "rejected" as const, code: "pivotDependencyCycle", message: "Pivot calculation contains a dependency cycle.", cycle: [...stack.slice(cycleStart).map(entry => entry.id), target], readyOrder});
      if (done.has(target)) continue;
      active.set(target, stack.length); stack.push({id: target, next: 0});
    }
  }
  return ownData({status: "prepared" as const, order, dependencies: Object.fromEntries(dependencies)});
}
