import type { BorderStyle, CellRange } from "@msheet/core/types";
import { getBorderSidesForPreset, type BorderPreset, type BorderSide } from "@msheet/core/borders";
import { getMergeBounds } from "@msheet/core/merges";
import { normalizeBounds, unionBounds } from "@msheet/core/bounds";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellBorderWrite } from "./cell-borders";
import { prepareRangeFormatting } from "./range-formatting";

/** Border presets operate on merged cell units and each containing selection
 * area. Root dispatch owns canonical edge precedence and protection. */
export function prepareBorderPreset(ranges: readonly Immutable<CellRange>[], preset: BorderPreset,
  style: Partial<BorderStyle>, grid: {readonly rows: number; readonly cols: number},
  merges: Readonly<Record<string, Immutable<CellRange>>>, budget: CalculationBudget) {
  if (!["all", "outer", "inner", "horizontal", "vertical", "top", "right", "bottom", "left", "none"].includes(preset))
    throw new TypeError("Invalid border preset.");
  const units = prepareRangeFormatting(ranges, {}, grid, budget, merges);
  if (!units.length) return ownData([] as CellBorderWrite[]);
  budget.charge("maxMaterializedCells", ranges.length);
  const areas = ranges.map(normalizeBounds), all = areas.reduce(unionBounds);
  const mergeCount = Object.keys(merges).length, writes: CellBorderWrite[] = [];
  for (const unit of units) {
    budget.charge("maxDependencyEdges", 1 + mergeCount);
    const bounds = getMergeBounds({merges}, unit);
    let containing = all;
    for (let index = areas.length - 1; index >= 0; index--) {
      budget.charge("maxCellReads", 1);
      const area = areas[index];
      if (bounds.topLeft.row >= area.topLeft.row && bounds.bottomRight.row <= area.bottomRight.row
        && bounds.topLeft.col >= area.topLeft.col && bounds.bottomRight.col <= area.bottomRight.col) {containing = area; break;}
    }
    const sides: readonly BorderSide[] = preset === "all" || preset === "none" ? ["top", "right", "bottom", "left"]
      : getBorderSidesForPreset(preset, bounds, containing);
    for (const side of sides) {
      const horizontal = side === "top" || side === "bottom";
      const start = horizontal ? bounds.topLeft.col : bounds.topLeft.row;
      const end = horizontal ? bounds.bottomRight.col : bounds.bottomRight.row;
      for (let offset = start; offset <= end; offset++) {
        budget.charge("maxMaterializedCells", 1);
        writes.push({row: horizontal ? side === "top" ? bounds.topLeft.row : bounds.bottomRight.row : offset,
          col: horizontal ? offset : side === "left" ? bounds.topLeft.col : bounds.bottomRight.col,
          side, style: preset === "none" ? null : style});
      }
    }
  }
  return ownData(writes);
}
