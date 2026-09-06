import type { CellCoord } from "@msheet/core/types";
import { CellEditor, readStoredCell, type CellStore } from "../internal/cell-store";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellInputWrite } from "./cell-input";

/** A child can only participate when the entire spill footprint is selected.
 * Only anchors become input writes; calculation removes their generated children. */
export function prepareClearContent(targets: readonly Immutable<CellCoord>[], calculated: CellStore<CalculatedCell>, budget: CalculationBudget) {
  const selected = new Set<string>(), checked = new Set<string>(), writes: CellInputWrite[] = [];
  const key = (cell: Immutable<CellCoord>) => `${cell.row}:${cell.col}`;
  for (const target of targets) {budget.charge("maxMaterializedCells", 1); selected.add(key(target));}
  for (const target of targets) {
    budget.charge("maxCellReads", 1);
    const cell = readStoredCell(calculated, target.row, target.col);
    const spill = cell.present ? cell.value.spill : undefined;
    if (spill?.kind === "child") {
      const anchorKey = key(spill.anchor);
      if (checked.has(anchorKey)) continue;
      budget.charge("maxCellReads", 1);
      const anchor = readStoredCell(calculated, spill.anchor.row, spill.anchor.col);
      const footprint = anchor.present ? anchor.value.spill : undefined;
      if (footprint?.kind !== "anchor") throw new TypeError("Spill result cells cannot be cleared independently from their anchor.");
      for (let row = spill.anchor.row; row < spill.anchor.row + footprint.height; row++)
        for (let col = spill.anchor.col; col < spill.anchor.col + footprint.width; col++) {
          budget.charge("maxCellReads", 1);
          if (!selected.has(key({row, col}))) throw new TypeError("Spill result cells require their complete footprint to be cleared.");
        }
      budget.charge("maxMaterializedCells", 1); checked.add(anchorKey);
    } else {
      budget.charge("maxMaterializedCells", 1); writes.push({...target, input: ""});
    }
  }
  return writes;
}

/** Clearing content retains inferred number formats as well as explicit ones.
 * Ordinary empty-input parsing can remove inferred formats, so restore them
 * after input semantics have prepared the content/table changes. */
export function retainClearedCellFormats(before: CellStore<AuthoredCell>, after: CellStore<AuthoredCell>,
  writes: readonly CellInputWrite[], budget: CalculationBudget) {
  const editor = new CellEditor<AuthoredCell>(after);
  for (const {row, col} of writes) {
    budget.charge("maxCellReads", 2);
    const original = readStoredCell(before, row, col), current = editor.read(row, col);
    if (!original.present || !original.value.format || current.present && current.value.format === original.value.format) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(row, col, {...(current.present ? current.value : {content: {kind: "literal" as const, input: "", value: null}}), format: original.value.format});
  }
  return editor.finish().cells;
}
