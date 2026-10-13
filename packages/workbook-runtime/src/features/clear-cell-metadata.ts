import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { CellCoord } from "@msheet/core/types";
import { CellEditor, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Content and table semantics have already been prepared for Clear All. */
export function prepareClearCellMetadata(cells: CellStore<AuthoredCell>, targets: readonly Immutable<CellCoord>[],
  mode: "formatting" | "all", budget: CalculationBudget) {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const {row, col} of targets) {
    budget.charge("maxCellReads", 1);
    const current = editor.read(row, col);
    if (!current.present) continue;
    const {format: _format, ...unformatted} = current.value;
    const next = mode === "all" ? {content: current.value.content} : unformatted;
    const empty = Object.keys(next).length === 1 && next.content.kind === "literal" && next.content.input === "" && next.content.value === null;
    if (equalData(next, current.value) && !(mode === "all" && empty)) continue;
    budget.charge("maxMaterializedCells", 1);
    if (empty) editor.delete(row, col);
    else editor.set(row, col, ownData(next));
  }
  return editor.finish();
}
