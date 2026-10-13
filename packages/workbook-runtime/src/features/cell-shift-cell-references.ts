import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { AuthoredCell } from "../model/workbook";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import type { CellShift } from "../internal/cell-shift";
import { equalData } from "../internal/equal-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { CalculationBudget } from "../model/calculation-limits";
import {validateCellShiftRectangularReference} from "./cell-shift-rectangular-reference";
import { rewriteCellShiftFormulaReferences, validateCellShiftFormulaReferences } from "./cell-shift-formula-references";

/** Workbook root calls this once per sheet after target-cell relocation. Cell
 * position does not determine the worksheet referenced by a formula or link. */
export function prepareCellShiftCellReferences(cells: CellStore<AuthoredCell>, hostName: string,
  target: {readonly id: string; readonly name: string}, shift: CellShift, budget: CalculationBudget) {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const [row, col, cell] of storedCells<AuthoredCell>(cells)) {
    budget.charge("maxCellReads", 1);
    let content = cell.content, hyperlink = cell.hyperlink;
    if (content.kind === "formula") {
      validateCellShiftFormulaReferences(content.formula, hostName, target.name, shift, budget);
      const formula = rewriteCellShiftFormulaReferences(content.formula, hostName, target.name, shift, budget);
      if (formula !== content.formula) content = {...content, formula};
    }
    if (hyperlink?.kind === "range" && hyperlink.sheetId === target.id) {
      if (hyperlink.areas !== undefined) {
        const mapped = [];
        for (const area of hyperlink.areas) {
          budget.charge("maxCellReads", 1);
          validateCellShiftRectangularReference(area, shift);
          const range = shift.mapRange(area);
          if (range) {budget.charge("maxMaterializedCells", 1); mapped.push(range);}
        }
        const areas = unionRuleRanges(mapped, budget);
        hyperlink = areas.length ? {...hyperlink, areas} : undefined;
      } else {
        validateCellShiftRectangularReference(hyperlink.range!, shift);
        const range = shift.mapRange(hyperlink.range!);
        hyperlink = range ? {...hyperlink, range} : undefined;
      }
    }
    if (content === cell.content && equalData(hyperlink, cell.hyperlink)) continue;
    const next = {...cell, content};
    if (hyperlink) next.hyperlink = hyperlink; else delete next.hyperlink;
    budget.charge("maxMaterializedCells", 1);
    editor.set(row, col, next);
  }
  return editor.finish();
}
