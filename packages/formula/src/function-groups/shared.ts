import {isCellCoordinate} from "@msheet/core/cell-address";
import type { ASTNode } from "../ast";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import type { EvalContext } from "../eval-context";
import { coerceScalarToNumeric, coerceToNumeric } from "../coercion";
import type { NumericValue } from "@msheet/core/numeric";
import { isArrayLikeValue, isReferenceValue, isMultiAreaReferenceValue, type FormulaResult } from "../reference-value";

export function collectNumbers(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
  options: {includeReferenceText?: boolean} = {},
): NumericValue[] | SpreadsheetError {
  const numbers: NumericValue[] = [];
  for (const arg of args) {
    if (arg.type === "range" && (!isCellCoordinate(arg.start.row, arg.start.col) || !isCellCoordinate(arg.end.row, arg.end.col))) return new SpreadsheetError(ErrorType.REF);
    const values = arg.type === "range"
      ? ctx.getRangeValues(
        arg.start.sheet ?? ctx.currentSheet,
        Math.min(arg.start.row, arg.end.row),
        Math.min(arg.start.col, arg.end.col),
        Math.max(arg.start.row, arg.end.row),
        Math.max(arg.start.col, arg.end.col),
      )
      : null;
    if (values) {
      for (const row of values) {
        for (const value of row) {
          if (isError(value)) return value;
          if (value === null || value === "" || (!options.includeReferenceText && typeof value === "string")) continue;
          const numeric = coerceScalarToNumeric(value, ctx);
          if (isError(numeric)) {
            if (typeof value === "string") continue;
            return numeric;
          }
          numbers.push(numeric);
        }
      }
      continue;
    }

    const value = evaluate(arg, ctx);
    if (isError(value)) return value;
    if (isArrayLikeValue(value)) {
      for (const row of value.values) {
        for (const cell of row) {
          if (isError(cell)) return cell;
          if (cell === null || cell === "" || (!options.includeReferenceText && (isReferenceValue(value) || isMultiAreaReferenceValue(value)) && typeof cell === "string")) continue;
          const numeric = coerceScalarToNumeric(cell, ctx);
          if (isError(numeric)) {
            if (typeof cell === "string") continue;
            return numeric;
          }
          numbers.push(numeric);
        }
      }
      continue;
    }
    if (value === null || value === "" || (!options.includeReferenceText && arg.type === "cellRef" && typeof value === "string")) continue;
    const numeric = coerceToNumeric(value, ctx);
    if (isError(numeric)) return numeric;
    numbers.push(numeric);
  }
  return numbers;
}

export function sumNumbers(numbers: NumericValue[], ctx: EvalContext): NumericValue {
  let total = ctx.numeric.fromNumber(0);
  for (const value of numbers) {
    total = ctx.numeric.add(total, value);
  }
  return total;
}

export function getCountArg(
  value: FormulaResult,
  ctx: EvalContext,
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx);
  if (isError(numeric)) return numeric;
  return Math.trunc(ctx.numeric.toApproxNumber(numeric));
}
