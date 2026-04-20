import type { FormulaFunctionDefinition } from "../function-definition";
import type { EvalContext } from "../evaluator";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import {
  createLiftedArrayValue,
  getLiftedElement,
  liftBinary,
  liftTernary,
  liftUnary,
  resolveArrayLiftShape,
} from "../array-lifting";
import { coerceToNumeric, coerceToText, isTruthyCellValue, isTruthyValue } from "../coercion";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import type { CellValue } from "../../core/types";
import type { NumericBackend } from "../../numeric";
import { isNumericValue } from "../../numeric";
import { extractLambdaDefinition } from "../lambda";
import type { ASTNode } from "../ast";

/**
 * AND/OR/XOR treat reference arguments per-cell (blanks/text ignored), but
 * direct scalar arguments follow stricter rules: blank → FALSE, text → #VALUE!.
 * The distinction comes from the original AST shape, not the evaluated value
 * — a single-cell reference still counts as a reference.
 */
function isDirectScalarArg(arg: ASTNode): boolean {
  return arg.type !== "cellRef" && arg.type !== "range";
}

function normalizeBlankFallbackCell(value: CellValue): CellValue {
  return value === null ? "" : value;
}

/**
 * Determine whether a scalar cell value counts as a logical input for AND/OR/XOR.
 * Excel rules for range/array arguments:
 *   - null (blank) → skip (do not count, do not error)
 *   - boolean → logical value, count it
 *   - number  → logical value (0 = false, non-zero = true), count it
 *   - text    → skip (ignored in refs/arrays; error if passed as a direct scalar)
 *   - error   → propagate immediately
 * Returns null to mean "skip this cell".
 */
function extractLogicalFromCell(
  cell: CellValue,
  numeric: NumericBackend,
): boolean | SpreadsheetError | null {
  if (cell === null) return null; // blank – skip
  if (isError(cell)) return cell;
  if (typeof cell === "boolean") return cell;
  if (typeof cell === "number") return cell !== 0;
  if (isNumericValue(cell)) return !numeric.isZero(cell);
  // text or anything else in a range is silently skipped
  return null;
}

/**
 * Scan all cells in an array-like or scalar value for logical inputs.
 * Returns the collected boolean values, or a SpreadsheetError on the first
 * encountered error cell, or #VALUE! if the argument is a direct text scalar.
 */
function collectLogicals(
  value: FormulaResult,
  numeric: NumericBackend,
  isDirectArg: boolean,
): boolean[] | SpreadsheetError {
  if (isArrayLikeValue(value)) {
    const found: boolean[] = [];
    for (const row of value.values) {
      for (const cell of row) {
        const result = extractLogicalFromCell(cell, numeric);
        if (result === null) continue; // skip blank/text
        if (isError(result)) return result;
        found.push(result);
      }
    }
    return found;
  }
  // Scalar argument (literal or cell ref reduced to scalar)
  const cell = value as CellValue;
  if (isError(cell)) return cell;
  if (typeof cell === "boolean") return [cell];
  if (typeof cell === "number") return [cell !== 0];
  if (isNumericValue(cell)) return [!numeric.isZero(cell)];
  if (cell === null) {
    // Reference cells: blanks are ignored. Direct scalars: blank → FALSE.
    return isDirectArg ? [false] : [];
  }
  // Text from a reference: ignored. Direct text scalar: Excel returns #VALUE!.
  if (!isDirectArg) return [];
  return new SpreadsheetError(ErrorType.VALUE);
}

function valuesAreEqual(
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): boolean {
  if (typeof left === "string" && typeof right === "string") {
    return left.toLowerCase() === right.toLowerCase();
  }

  const leftNumeric = coerceToNumeric(left, ctx.numeric);
  const rightNumeric = coerceToNumeric(right, ctx.numeric);
  if (isError(leftNumeric) || isError(rightNumeric)) {
    return coerceToText(left, ctx.numeric) === coerceToText(right, ctx.numeric);
  }

  return ctx.numeric.equals(leftNumeric, rightNumeric);
}

function liftIfsBranches(
  conditions: readonly FormulaResult[],
  values: readonly FormulaResult[],
  ctx: EvalContext,
): FormulaResult {
  const shape = resolveArrayLiftShape([...conditions, ...values]);
  if (isError(shape)) return shape;
  if (shape === null) return new SpreadsheetError(ErrorType.VALUE);

  return createLiftedArrayValue(shape, (position) => {
    for (let index = 0; index < conditions.length; index += 1) {
      const conditionCell = getLiftedElement(
        conditions[index],
        position.rowIndex,
        position.colIndex,
      );
      if (isError(conditionCell)) return conditionCell;
      // Excel requires each per-cell logical_test to be exactly TRUE or FALSE
      if (typeof conditionCell !== "boolean") {
        return new SpreadsheetError(ErrorType.VALUE, "IFS logical_test must be TRUE or FALSE");
      }
      if (conditionCell) {
        return getLiftedElement(values[index], position.rowIndex, position.colIndex);
      }
    }

    return new SpreadsheetError(ErrorType.NA, "IFS did not find a matching condition");
  });
}

function liftSwitchCases(
  expression: FormulaResult,
  caseValues: readonly FormulaResult[],
  resultValues: readonly FormulaResult[],
  defaultValue: FormulaResult | null,
  ctx: EvalContext,
): FormulaResult {
  const liftedInputs = defaultValue === null
    ? [expression, ...caseValues, ...resultValues]
    : [expression, ...caseValues, ...resultValues, defaultValue];
  const shape = resolveArrayLiftShape(liftedInputs);
  if (isError(shape)) return shape;
  if (shape === null) return new SpreadsheetError(ErrorType.VALUE);

  return createLiftedArrayValue(shape, (position) => {
    const expressionCell = getLiftedElement(
      expression,
      position.rowIndex,
      position.colIndex,
    );
    if (isError(expressionCell)) return expressionCell;

    for (let index = 0; index < caseValues.length; index += 1) {
      const caseCell = getLiftedElement(
        caseValues[index],
        position.rowIndex,
        position.colIndex,
      );
      if (isError(caseCell)) return caseCell;
      if (valuesAreEqual(expressionCell, caseCell, ctx)) {
        return getLiftedElement(resultValues[index], position.rowIndex, position.colIndex);
      }
    }

    if (defaultValue !== null) {
      return getLiftedElement(defaultValue, position.rowIndex, position.colIndex);
    }

    return new SpreadsheetError(ErrorType.NA, "SWITCH did not find a matching case");
  });
}

export const LOGICAL_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "true",
    canonicalName: "TRUE",
    category: "logical",
    localizedNames: {
      en: ["TRUE"],
      fr: ["VRAI"],
    },
    impl: (args) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return true;
    },
  },
  {
    id: "false",
    canonicalName: "FALSE",
    category: "logical",
    localizedNames: {
      en: ["FALSE"],
      fr: ["FAUX"],
    },
    impl: (args) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return false;
    },
  },
  {
    id: "lambda",
    canonicalName: "LAMBDA",
    category: "logical",
    impl: (args) => {
      const lambda = extractLambdaDefinition({
        type: "functionCall",
        functionId: "lambda",
        sourceName: "LAMBDA",
        args,
        span: { start: 0, end: 0 },
      });
      if (isError(lambda)) return lambda;
      return new SpreadsheetError(ErrorType.CALC);
    },
  },
  {
    id: "if",
    canonicalName: "IF",
    category: "logical",
    localizedNames: {
      en: ["IF"],
      fr: ["SI"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE, "IF requires 2 or 3 arguments");
      }
      const condition = evaluate(args[0], ctx);
      if (isError(condition)) return condition;
      if (isArrayLikeValue(condition)) {
        const trueValue = evaluate(args[1], ctx);
        const falseValue = args.length === 3 ? evaluate(args[2], ctx) : false;
        return liftTernary(
          condition,
          trueValue,
          falseValue,
          (conditionCell, trueCell, falseCell) => {
            if (isError(conditionCell)) return conditionCell;
            return isTruthyCellValue(conditionCell, ctx.numeric) ? trueCell : falseCell;
          },
          { propagateErrors: false },
        );
      }
      if (isTruthyValue(condition, ctx.numeric)) {
        return evaluate(args[1], ctx);
      }
      return args.length === 3 ? evaluate(args[2], ctx) : false;
    },
  },
  {
    id: "iferror",
    canonicalName: "IFERROR",
    category: "logical",
    localizedNames: {
      en: ["IFERROR"],
      fr: ["SIERREUR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const fallback = evaluate(args[1], ctx);
      return liftBinary(
        value,
        fallback,
        (valueCell, fallbackCell) => (
          isError(valueCell) ? normalizeBlankFallbackCell(fallbackCell) : valueCell
        ),
        { propagateErrors: false },
      );
    },
  },
  {
    id: "ifna",
    canonicalName: "IFNA",
    category: "logical",
    localizedNames: {
      en: ["IFNA"],
      fr: ["SI.NON.DISP"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const fallback = evaluate(args[1], ctx);
      return liftBinary(
        value,
        fallback,
        (valueCell, fallbackCell) => (
          isError(valueCell) && valueCell.type === ErrorType.NA
            ? normalizeBlankFallbackCell(fallbackCell)
            : valueCell
        ),
        { propagateErrors: false },
      );
    },
  },
  {
    id: "and",
    canonicalName: "AND",
    category: "logical",
    localizedNames: {
      en: ["AND"],
      fr: ["ET"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE, "AND requires at least one argument");
      let foundAny = false;
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        const logicals = collectLogicals(value, ctx.numeric, isDirectScalarArg(arg));
        if (isError(logicals)) return logicals;
        for (const b of logicals) {
          foundAny = true;
          if (!b) return false;
        }
      }
      if (!foundAny) return new SpreadsheetError(ErrorType.VALUE, "AND found no logical values");
      return true;
    },
  },
  {
    id: "xor",
    canonicalName: "XOR",
    category: "logical",
    localizedNames: {
      en: ["XOR"],
      fr: ["XOR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE, "XOR requires at least one argument");
      let truthyCount = 0;
      let foundAny = false;
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        const logicals = collectLogicals(value, ctx.numeric, isDirectScalarArg(arg));
        if (isError(logicals)) return logicals;
        for (const b of logicals) {
          foundAny = true;
          if (b) truthyCount += 1;
        }
      }
      if (!foundAny) return new SpreadsheetError(ErrorType.VALUE, "XOR found no logical values");
      return truthyCount % 2 === 1;
    },
  },
  {
    id: "or",
    canonicalName: "OR",
    category: "logical",
    localizedNames: {
      en: ["OR"],
      fr: ["OU"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE, "OR requires at least one argument");
      let foundAny = false;
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        const logicals = collectLogicals(value, ctx.numeric, isDirectScalarArg(arg));
        if (isError(logicals)) return logicals;
        for (const b of logicals) {
          foundAny = true;
          if (b) return true;
        }
      }
      if (!foundAny) return new SpreadsheetError(ErrorType.VALUE, "OR found no logical values");
      return false;
    },
  },
  {
    id: "ifs",
    canonicalName: "IFS",
    category: "logical",
    localizedNames: {
      en: ["IFS"],
      fr: ["IFS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length % 2 !== 0) {
        return new SpreadsheetError(ErrorType.VALUE, "IFS requires condition/value pairs");
      }

      const conditions: FormulaResult[] = [];
      let arrayMode = false;

      for (let index = 0; index < args.length; index += 2) {
        const condition = evaluate(args[index], ctx);
        if (!arrayMode && isError(condition)) return condition;
        conditions.push(condition);

        if (arrayMode) continue;
        if (isArrayLikeValue(condition)) {
          arrayMode = true;
          continue;
        }
        // Excel requires each logical_test to be exactly TRUE or FALSE
        if (typeof condition !== "boolean") {
          return new SpreadsheetError(ErrorType.VALUE, "IFS logical_test must be TRUE or FALSE");
        }
        if (condition) {
          return evaluate(args[index + 1], ctx);
        }
      }

      if (!arrayMode) {
        return new SpreadsheetError(ErrorType.NA, "IFS did not find a matching condition");
      }

      const values = args
        .filter((_arg, index) => index % 2 === 1)
        .map((arg) => evaluate(arg, ctx));

      return liftIfsBranches(conditions, values, ctx);
    },
  },
  {
    id: "switch",
    canonicalName: "SWITCH",
    category: "logical",
    localizedNames: {
      en: ["SWITCH"],
      fr: ["SWITCH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3) {
        return new SpreadsheetError(ErrorType.VALUE, "SWITCH requires an expression and at least one case/value pair");
      }

      const expression = evaluate(args[0], ctx);
      if (isError(expression)) return expression;

      const hasDefault = (args.length - 1) % 2 === 1;
      const defaultIndex = hasDefault ? args.length - 1 : -1;
      const pairEnd = hasDefault ? defaultIndex : args.length;
      const caseValues: FormulaResult[] = [];
      let arrayMode = isArrayLikeValue(expression);

      for (let index = 1; index < pairEnd; index += 2) {
        const caseValue = evaluate(args[index], ctx);
        if (!arrayMode && isError(caseValue)) return caseValue;
        caseValues.push(caseValue);

        if (arrayMode) continue;
        if (isArrayLikeValue(caseValue)) {
          arrayMode = true;
          continue;
        }
        if (valuesAreEqual(expression, caseValue, ctx)) {
          return evaluate(args[index + 1], ctx);
        }
      }

      if (!arrayMode) {
        if (hasDefault) {
          return evaluate(args[defaultIndex], ctx);
        }

        return new SpreadsheetError(ErrorType.NA, "SWITCH did not find a matching case");
      }

      const resultValues: FormulaResult[] = [];
      for (let index = 2; index < pairEnd; index += 2) {
        resultValues.push(evaluate(args[index], ctx));
      }

      const defaultValue = hasDefault ? evaluate(args[defaultIndex], ctx) : null;
      return liftSwitchCases(expression, caseValues, resultValues, defaultValue, ctx);
    },
  },
  {
    id: "not",
    canonicalName: "NOT",
    category: "logical",
    localizedNames: {
      en: ["NOT"],
      fr: ["NON"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => !isTruthyCellValue(cell, ctx.numeric));
    },
  },
];
