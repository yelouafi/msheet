import {isCellCoordinate} from "@msheet/core/cell-address";
import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType} from "@msheet/formula/tokens";
import {hasPartialFormulaRangeReferenceForMove, rewriteFormulaReferencesForMove, type MoveFormulaReferenceOptions} from "@msheet/formula-language";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CellContent} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";

/** Rewrite one surviving formula owner. Name/program bindings and other durable
 * reference owners must be composed by the move coordinator before publication. */
export function moveCellContent(content: Immutable<CellContent>, options: MoveFormulaReferenceOptions,
  budget: CalculationBudget): Immutable<CellContent> {
  for (const coord of [options.sourceStart, options.sourceEnd])
    if (!isCellCoordinate(coord.row as number, coord.col as number))
      throw new TypeError("Cell move coordinates must be nonnegative safe integers.");
  const end = {row: options.targetStart.row + options.sourceEnd.row - options.sourceStart.row,
    col: options.targetStart.col + options.sourceEnd.col - options.sourceStart.col};
  if (!isCellCoordinate(options.targetStart.row, options.targetStart.col) || options.sourceEnd.row < options.sourceStart.row || options.sourceEnd.col < options.sourceStart.col
    || !isCellCoordinate(end.row as number, end.col as number))
    throw new TypeError("Cell move requires ordered ranges with valid destination coordinates.");
  budget.charge("maxCellReads", 1);
  if (content.kind !== "formula") return ownData(content);
  // Bound the scan before tokenization, then reserve output expansion only for
  // address tokens. Strings/operators cannot grow into qualified references.
  // The syntax helpers perform three more input scans (including preflight).
  budget.charge("maxExpressionSteps", (content.formula.length + 1) * 4);
  let tokens;
  try { tokens = tokenize(content.formula, {decimalSeparator: "."}); }
  catch { return ownData(content); }
  const names = [options.sourceSheetName, options.targetSheetName, options.referenceHostSheetName, options.outputHostSheetName];
  // A safe-integer address fits within 64 characters including anchors and
  // punctuation. Quoting a worksheet name can double its length.
  const expansion = 64 + Math.max(...names.map(name => name.length)) * 2;
  for (const token of tokens) if (token.type === TokenType.CellRef || token.type === TokenType.ColumnRange || token.type === TokenType.RowRange) budget.charge("maxExpressionSteps", expansion);
  if (hasPartialFormulaRangeReferenceForMove(content.formula, options))
    throw new TypeError("Cannot safely update a formula range that partially intersects this move or has unproven geometry. Partial references support only non-overlapping same-sheet edge strips whose destination stays inside the remaining reference; other partial, overlapping or unproven ranges are unsupported.");
  const formula = rewriteFormulaReferencesForMove(content.formula, options);
  return formula === content.formula ? ownData(content) : ownData({kind: "formula", formula});
}
