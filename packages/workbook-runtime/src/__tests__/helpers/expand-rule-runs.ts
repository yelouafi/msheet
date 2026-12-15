import {translateFormulaReferences} from "@msheet/formula-language";
import type {WorkbookRuleFormulaRun} from "../../index";

/** Sample finite runs for existing literal caller oracles. Production consumers
 * use the rectangles directly; this helper has no read or mutation authority. */
export function expandRuns(runs: readonly WorkbookRuleFormulaRun[] | null) {
  if (runs === null) return null;
  const cells = runs.flatMap(run => {
    const result = [];
    for (let row = run.range.start.row; row <= run.range.end.row; row++) for (let col = run.range.start.col; col <= run.range.end.col; col++) {
      result.push({cell: {row, col}, formulas: run.formulas.map(slot => ({formula: slot.formula,
        input: translateFormulaReferences(slot.input, row - run.range.start.row, col - run.range.start.col)}))});
    }
    return result;
  });
  return cells.sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col);
}
