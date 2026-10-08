import type { AxisSplice } from "../internal/axis-splice";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { projectStructuralGeneratedReferenceRanges } from "./structural-generated-reference-ranges";
import { projectStructuralPivotAnchor } from "./structural-pivot-anchors";

/** Historical regions are plain owned data. Their destination must follow the
 * recorded splice, and their source ownership must be unambiguous. */
export function decodeDocumentGeneratedReferenceRegions(input: unknown, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Invalid generated reference regions.");
  budget.charge("maxMaterializedCells", input.length);
  const point = (input: unknown) => {
    const value = record(input, ["row", "col"]);
    if (![value.row, value.col].every(n => typeof n === "number" && Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid generated reference coordinate.");
    return {row: value.row as number, col: value.col as number};
  };
  const regions: GeneratedReferenceRegion[] = [];
  for (let i = 0; i < input.length; i++) {
    const field = Object.getOwnPropertyDescriptor(input, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid generated reference region entry.");
    const value = record(field.value, ["id", "range", "destination"]), raw = record(value.range, ["start", "end"]);
    if (typeof value.id !== "string" || !value.id.trim()) throw new TypeError("Invalid generated reference owner identity.");
    const range = {start: point(raw.start), end: point(raw.end)}, destination = point(value.destination);
    if (range.start.row > range.end.row || range.start.col > range.end.col || range.end[axis] >= splice.size)
      throw new TypeError("Invalid historical generated reference range.");
    const expected = projectStructuralPivotAnchor(range.start, axis, splice);
    if (destination.row !== expected.row || destination.col !== expected.col) throw new TypeError("Generated reference destination disagrees with its splice.");
    regions.push({id: value.id, range, destination});
  }
  // Shared geometry validation checks overlap, duplicate IDs and extent overflow.
  const zero = {row: 0, col: 0};
  projectStructuralGeneratedReferenceRanges({start: zero, end: zero}, regions, axis, splice, budget);
  return ownData(regions);
}
