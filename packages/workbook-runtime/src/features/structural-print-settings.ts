import {spansWholeAxis} from "@msheet/core/cell-address";
import type { WorksheetPrintSettings } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Durable print regions and boundaries only; page layout remains a consumer. */
export function prepareStructuralPrintSettings(current: Immutable<WorksheetPrintSettings> | undefined,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  if (current === undefined) return current;
  const next = {...current};
  if (current.printArea !== undefined) {
    const areas = [];
    for (const area of current.printArea) {
      budget.charge("maxCellReads", 1);
      const projected = spansWholeAxis(area, axis) ? area : projectStructuralRange(area, axis, splice);
      if (projected) {budget.charge("maxMaterializedCells", 1); areas.push(projected);}
    }
    next.printArea = areas;
  }
  const titleKey = axis === "row" ? "repeatRows" : "repeatColumns", title = current[titleKey];
  if (title) {
    budget.charge("maxCellReads", 1);
    const interval = splice.mapInterval(title.start, title.end);
    if (interval) next[titleKey] = {start: interval[0], end: interval[1]};
    else delete next[titleKey];
  }
  const breakKey = axis === "row" ? "manualRowBreaks" : "manualColumnBreaks", breaks = current[breakKey];
  if (breaks !== undefined) {
    const result: number[] = [], seen = new Set<number>();
    for (const index of breaks) {
      budget.charge("maxCellReads", 1);
      // A break belongs to the boundary before its row/column. Deleted
      // boundaries converge at the deletion start rather than disappearing.
      const destination = splice.mapIndex(index) ?? splice.index;
      if (destination <= 0 || destination >= splice.nextSize || seen.has(destination)) continue;
      budget.charge("maxMaterializedCells", 1);
      seen.add(destination); result.push(destination);
    }
    next[breakKey] = result;
  }
  return equalData(current, next) ? current : ownData(next);
}
