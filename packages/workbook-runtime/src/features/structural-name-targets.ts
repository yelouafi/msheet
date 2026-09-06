import { equalData } from "../internal/equal-data";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { projectStructuralAreaReference } from "./structural-area-reference";
import { serializeSheetName } from "@msheet/formula-language";
import { colToLetter } from "@msheet/core/cell-address";
import type { NamedRange } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Rectangular name targets only. Formula names require formula/base-cell
 * projection; Pivot result names are rematerialized by their semantic owner.
 * Split targets become absolute reference expressions, the canonical general
 * named-reference representation, instead of a second stored geometry cache. */
export function prepareStructuralNameTargets(names: Readonly<Record<string, Immutable<NamedRange>>>,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generated?: {readonly sheetName: string; readonly regions: readonly GeneratedReferenceRegion[]}) {
  const result: Record<string, Immutable<NamedRange>> = Object.create(null);
  let changed = false;
  for (const key in names) {
    if (!Object.hasOwn(names, key)) continue;
    budget.charge("maxCellReads", 1);
    budget.charge("maxMaterializedCells", 1);
    const name = names[key];
    result[key] = name;
    if (name.sheetId !== sheetId || name.refersTo !== undefined || name.source || name.referenceError) continue;
    if (generated?.regions.length) {
      const projected = projectStructuralAreaReference({sheetId, areas: [{start: name.start, end: name.end}]},
        sheetId, axis, splice, generated.regions, budget);
      if (projected && projected.areas.length > 1) {
        const qualifier = serializeSheetName(generated.sheetName);
        const ref = (point: {readonly row: number; readonly col: number}) => `$${colToLetter(point.col)}$${point.row + 1}`;
        const pieces = projected.areas.map(area => `${qualifier}!${ref(area.start)}:${ref(area.end)}`);
        const refersTo = `=(${pieces.join(",")})`;
        budget.charge("maxExpressionSteps", refersTo.length);
        result[key] = ownData({...name, refersTo, baseCell: {row: 0, col: 0}});
      } else if (projected) {
        const area = projected.areas[0];
        result[key] = ownData({...name,
          start: {row: name.start.row <= name.end.row ? area.start.row : area.end.row,
            col: name.start.col <= name.end.col ? area.start.col : area.end.col},
          end: {row: name.start.row <= name.end.row ? area.end.row : area.start.row,
            col: name.start.col <= name.end.col ? area.end.col : area.start.col},
        });
      } else result[key] = ownData({...name, referenceError: "#REF!" as const});
      if (equalData(result[key], name)) result[key] = name;
      else changed = true;
      continue;
    }
    const range = projectStructuralRange(name, axis, splice);
    if (range === name) continue;
    result[key] = ownData(range ? {...name, start: range.start, end: range.end} : {...name, referenceError: "#REF!" as const});
    changed = true;
  }
  return changed ? ownData(result) : names;
}
