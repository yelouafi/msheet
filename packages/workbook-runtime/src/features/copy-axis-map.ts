import {MAX_COLS, MAX_ROWS} from "@msheet/core/cell-address";
import {ownData} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";

/** Replace a destination interval from PRE sparse overrides, including source
 * gaps. Work is proportional to map entries, never to the number of lanes. */
export function copyAxisMap<T extends number | boolean>(source: Readonly<Record<number, T>>, destination: Readonly<Record<number, T>>,
  count: number, first: number, last: number, start: number, axis: "row" | "column", kind: "dimension" | "visibility", budget: CalculationBudget) {
  const maximum = axis === "row" ? MAX_ROWS : MAX_COLS, end = start + last - first;
  if (!Number.isSafeInteger(count) || count < 1 || count > maximum
    || ![first, last, start, end].every(n => Number.isSafeInteger(n) && n >= 0 && n < maximum)
    || first > last || end >= count) throw new TypeError("Axis-copy destination must fit inside the worksheet.");
  const next: Record<number, T> = {};
  const visit = (map: Readonly<Record<number, T>>, copying: boolean) => {
    for (const key in map) if (Object.hasOwn(map, key)) {
      budget.charge("maxCellReads", 1);
      const index = Number(key), value = map[index];
      if (!Number.isSafeInteger(index) || index < 0 || index >= maximum || String(index) !== key
        || (kind === "dimension" ? typeof value !== "number" || !Number.isFinite(value) || value < 0 : typeof value !== "boolean"))
        throw new TypeError("Invalid axis override.");
      if (copying ? index >= first && index <= last : index < start || index > end) {
        if (kind === "visibility" && !value) continue;
        budget.charge("maxMaterializedCells", 1);
        next[copying ? start + index - first : index] = value;
      }
    }
  };
  visit(destination, false); visit(source, true);
  return equalData(next, destination) ? destination : ownData(next);
}
