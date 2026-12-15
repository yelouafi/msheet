import {PackedCellCodec} from "../internal/packed-cell-codec";
import { cellKey } from "@msheet/core/cell-address";
import { normalizeBounds, doBoundsIntersect } from "@msheet/core/bounds";
import { type MergeSelectionMode } from "@msheet/core/merges";
import type { CellRange, MergeRegion } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import { CellEditor } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { planCellMerge, validateCellMergeRange, type CellMergeInput } from "./cell-merge-plan";

export function prepareCellMerges(input: CellMergeInput, command: {readonly kind: "cells.merge"; readonly range: Immutable<CellRange>; readonly mode: MergeSelectionMode; readonly coveredContent: "reject" | "discard"}
  | {readonly kind: "cells.unmerge"; readonly range: Immutable<CellRange>}, budget: CalculationBudget) {
  const bounds = validateCellMergeRange(command.range, input.grid), editor = new CellEditor<AuthoredCell>(input.cells, new PackedCellCodec<AuthoredCell>());
  let merges = input.merges;
  const copy = () => {
    if (merges !== input.merges) return;
    const next: Record<string, Immutable<MergeRegion>> = Object.create(null);
    for (const id in input.merges) {
      if (!Object.hasOwn(input.merges, id)) continue;
      budget.charge("maxMaterializedCells", 1);
      next[id] = input.merges[id];
    }
    merges = next;
  };
  if (command.kind === "cells.unmerge") {
    for (const id in input.merges) {
      if (!Object.hasOwn(input.merges, id)) continue;
      budget.charge("maxCellReads", 1);
      const merge = input.merges[id];
      if (doBoundsIntersect(bounds, normalizeBounds(merge))) {copy(); delete (merges as Record<string, Immutable<MergeRegion>>)[id];}
    }
  } else {
    if (!["all", "horizontal", "vertical"].includes(command.mode) || !["reject", "discard"].includes(command.coveredContent)) throw new TypeError("Invalid merge mode or covered-content policy.");
    const plan = planCellMerge(input, command.range, command.mode, budget);
    if (plan.covered.length && command.coveredContent === "reject") throw new TypeError("Merge would discard covered cell data.");
    for (const {row, col} of plan.covered) editor.delete(row, col);
    for (const target of plan.targets) {
      copy(); (merges as Record<string, Immutable<MergeRegion>>)[cellKey(target.topLeft.row, target.topLeft.col)] = {start: target.topLeft, end: target.bottomRight};
    }
  }
  return {merges: ownData(merges), ...editor.finish()};
}
