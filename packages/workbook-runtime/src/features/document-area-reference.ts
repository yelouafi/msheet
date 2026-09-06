import type { AreaReference } from "../model/area-reference";
import { readDocumentRecord as record } from "../model/document-record";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { CalculationBudget } from "../model/calculation-limits";

/** Decode exact membership and take ownership without enumerating member cells.
 * Consumers validate worksheet existence and any consumer-specific grid bounds. */
export function decodeDocumentAreaReference(input: unknown, budget: CalculationBudget): Immutable<AreaReference> {
  const value = record(input, ["sheetId", "areas"]);
  if (typeof value.sheetId !== "string" || !value.sheetId.trim()) throw new TypeError("Invalid area reference worksheet.");
  budget.charge("maxExpressionSteps", value.sheetId.length);
  const raw = value.areas;
  if (!Array.isArray(raw) || Object.getPrototypeOf(raw) !== Array.prototype || !raw.length)
    throw new TypeError("Expected nonempty reference areas.");
  budget.charge("maxMaterializedCells", raw.length);
  for (const key of Reflect.ownKeys(raw)) {
    if (key === "length") continue;
    if (typeof key !== "string" || !/^(0|[1-9][0-9]*)$/.test(key) || Number(key) >= raw.length)
      throw new TypeError("Invalid reference area array field.");
  }
  const point = (input: unknown) => {
    const value = record(input, ["row", "col"]);
    if (![value.row, value.col].every(n => typeof n === "number" && Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid area reference coordinate.");
    return {row: value.row as number, col: value.col as number};
  };
  const areas = [];
  for (let i = 0; i < raw.length; i++) {
    const field = Object.getOwnPropertyDescriptor(raw, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid reference area entry.");
    const range = record(field.value, ["start", "end"]), start = point(range.start), end = point(range.end);
    if (start.row > end.row || start.col > end.col) throw new TypeError("Unordered reference area.");
    areas.push({start, end});
  }
  return ownData({sheetId: value.sheetId, areas: unionRuleRanges(areas, budget)});
}
