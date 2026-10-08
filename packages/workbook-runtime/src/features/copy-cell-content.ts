import {rewriteFormulaReferenceCoordinates} from "@msheet/formula-language";
import type {CellCoord} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CellContent} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";

/** Copy-relative authored content only. Historical name/structured-reference
 * bindings remain separate participants in whole-range transfer preparation. */
export function copyCellContent(content: Immutable<CellContent>, source: Readonly<CellCoord>, destination: Readonly<CellCoord>,
  sourceSheetName: string, budget: CalculationBudget): Immutable<CellContent> {
  for (const coord of [source, destination]) if (![coord.row, coord.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Cell copy coordinates must be nonnegative safe integers.");
  budget.charge("maxCellReads", 1);
  if (content.kind !== "formula") return ownData(content);
  const rowOffset = destination.row - source.row, colOffset = destination.col - source.col;
  // Bound tokenization, reference scanning and output assembly before parsing.
  // Constants and quoted text cannot expand into coordinate strings.
  budget.charge("maxExpressionSteps", (content.formula.length + 1) * 4);
  const formula = rewriteFormulaReferenceCoordinates(content.formula, {hostSheetName: sourceSheetName, targetSheetName: null,
    mapRange: (start, end, anchors) => {
      // Reserve both safe-integer A1 endpoints before formatting them. Sheet
      // qualifiers are retained verbatim by this coordinate-only transform.
      budget.charge("maxExpressionSteps", 64);
      const translate = (coord: Readonly<CellCoord>, flags: {readonly absRow: boolean; readonly absCol: boolean}) => ({
        row: flags.absRow ? coord.row : coord.row + rowOffset,
        col: flags.absCol ? coord.col : coord.col + colOffset,
      });
      const nextStart = translate(start, anchors.start), nextEnd = translate(end, anchors.end);
      return [nextStart.row, nextStart.col, nextEnd.row, nextEnd.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)
        ? {start: nextStart, end: nextEnd} : null;
    }});
  return ownData({kind: "formula", formula});
}
