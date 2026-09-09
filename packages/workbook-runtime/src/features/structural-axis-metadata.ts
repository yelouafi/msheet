import type { AxisSplice } from "../internal/axis-splice";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

interface AxisMetadata {
  readonly sizes: Readonly<Record<number, number>>;
  readonly hidden?: Readonly<Record<number, boolean>>;
  readonly frozen?: number;
}

/** One axis's durable dimensions, manual visibility and frozen prefix. Filter
 * visibility is derived separately and must never enter this participant. */
export function prepareStructuralAxisMetadata(input: AxisMetadata, splice: AxisSplice, budget: CalculationBudget): AxisMetadata {
  const project = <T extends number | boolean>(current: Readonly<Record<number, T>>) => {
    const next: Record<number, T> = Object.create(null);
    let changed = false;
    for (const key in current) {
      if (!Object.hasOwn(current, key)) continue;
      budget.charge("maxCellReads", 1);
      const index = Number(key);
      if (String(index) !== key) throw new TypeError("Noncanonical worksheet axis index.");
      const destination = splice.mapIndex(index);
      changed ||= destination !== index;
      if (destination !== null) {
        budget.charge("maxMaterializedCells", 1);
        next[destination] = current[index];
      }
    }
    return changed ? ownData(next) : current;
  };
  const sizes = project(input.sizes), hidden = input.hidden === undefined ? undefined : project(input.hidden);
  let frozen = input.frozen;
  if (frozen !== undefined) {
    if (!Number.isSafeInteger(frozen) || frozen < 0 || frozen >= splice.size) throw new TypeError("Invalid frozen axis prefix.");
    if (splice.kind === "insert") {
      if (splice.index < frozen) frozen = Math.min(frozen + splice.count, splice.nextSize - 1);
    } else {
      frozen -= Math.max(0, Math.min(frozen, splice.index + splice.count) - splice.index);
      frozen = Math.min(frozen, splice.nextSize - 1);
    }
  }
  if (sizes === input.sizes && hidden === input.hidden && frozen === input.frozen) return input;
  return ownData({sizes, ...(hidden === undefined ? {} : {hidden}), ...(frozen === undefined ? {} : {frozen})});
}
