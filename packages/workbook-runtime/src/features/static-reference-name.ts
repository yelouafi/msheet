import {isCellCoordinate} from "@msheet/core/cell-address";
import { ownData } from "../internal/owned-data";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/tokenizer";
import type { ASTNode } from "@msheet/formula/ast";
import type { CalculationBudget } from "../model/calculation-limits";

/** A chart can retain a name expressed entirely as qualified absolute cells,
 * rectangles, or unions. Relative, computed, and error-valued names need a
 * separate evaluation contract and do not qualify as static chart sources. */
export function readStaticReferenceName(formula: string, budget: CalculationBudget) {
  budget.charge("maxExpressionSteps", formula.length);
  if (!formula.startsWith("=")) return undefined;
  let ast: ASTNode;
  try {ast = parse(tokenize(formula.slice(1), {decimalSeparator: "."}));} catch {return undefined;}
  const pending = [ast];
  const areas = [];
  while (pending.length) {
    budget.charge("maxExpressionSteps", 1);
    const node = pending.pop()!;
    if (node.type === "union") {
      if (!node.areas.length) return undefined;
      budget.charge("maxMaterializedCells", node.areas.length);
      for (let index = node.areas.length - 1; index >= 0; index--) pending.push(node.areas[index]);
      continue;
    }
    const refs = node.type === "cellRef" ? [node.ref] : node.type === "range" ? [node.start, node.end] : undefined;
    if (!refs || refs.some(ref => !ref.sheet || !ref.absRow || !ref.absCol
      || !isCellCoordinate(ref.row as number, ref.col as number))) return undefined;
    const start = refs[0], end = refs[refs.length - 1];
    if (start.sheet !== end.sheet) return undefined;
    budget.charge("maxMaterializedCells", 1);
    areas.push({sheetName: start.sheet!, range: {
      start: {row: Math.min(start.row, end.row), col: Math.min(start.col, end.col)},
      end: {row: Math.max(start.row, end.row), col: Math.max(start.col, end.col)},
    }});
  }
  return ownData(areas);
}

export function isStaticReferenceName(formula: string, budget: CalculationBudget): boolean {
  return readStaticReferenceName(formula, budget) !== undefined;
}
