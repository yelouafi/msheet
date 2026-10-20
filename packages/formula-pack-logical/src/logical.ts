import type { ASTNode } from "@msheet/formula/ast";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaCallArgument, FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { coerceToNumeric, coerceToText, isTruthyCellValue, isTruthyValue } from "@msheet/formula/coercion";
import { bindAstFormulaArguments, liftFormulaResults } from "@msheet/formula/function-runner";
import { isArrayLikeValue, isReferenceValue, getReferenceTopLeftValue, type FormulaResult } from "@msheet/formula/reference-value";
import type { CellValue } from "@msheet/core/types";
import type { NumericBackend } from "@msheet/core/numeric";
import { isNumericValue } from "@msheet/core/numeric";
import { extractLambdaDefinition } from "@msheet/formula/lambda";
import {evaluateLet,evaluateLetResult} from "./let";
import {formulaValue,formulaResult,type FormulaEvaluationResult} from "@msheet/formula/reference-value";
import {getLiftedElement} from "@msheet/formula/array-lifting";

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
  return liftFormulaResults(
    [...conditions, ...values],
    (cells) => {
      const conditionCells = cells.slice(0, conditions.length);
      const valueCells = cells.slice(conditions.length);

      for (let index = 0; index < conditionCells.length; index += 1) {
        const conditionCell = conditionCells[index];
        if (isError(conditionCell)) return conditionCell;
        // Excel requires each per-cell logical_test to be exactly TRUE or FALSE
        if (typeof conditionCell !== "boolean") {
          return new SpreadsheetError(ErrorType.VALUE, "IFS logical_test must be TRUE or FALSE");
        }
        if (conditionCell) {
          return valueCells[index] ?? null;
        }
      }

      return new SpreadsheetError(ErrorType.NA, "IFS did not find a matching condition");
    },
    { propagateErrors: false, resources: ctx.resources },
  );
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

  return liftFormulaResults(
    liftedInputs,
    (cells) => {
      const expressionCell = cells[0] ?? null;
      if (isError(expressionCell)) return expressionCell;

      const caseCells = cells.slice(1, 1 + caseValues.length);
      const resultCells = cells.slice(1 + caseValues.length, 1 + caseValues.length + resultValues.length);
      const defaultCell = defaultValue === null ? null : cells[cells.length - 1] ?? null;

      for (let index = 0; index < caseCells.length; index += 1) {
        const caseCell = caseCells[index];
        if (isError(caseCell)) return caseCell;
        if (valuesAreEqual(expressionCell, caseCell, ctx)) {
          return resultCells[index] ?? null;
        }
      }

      if (defaultValue !== null) {
        return defaultCell;
      }

      return new SpreadsheetError(ErrorType.NA, "SWITCH did not find a matching case");
    },
    { propagateErrors: false, resources: ctx.resources },
  );
}

function liftIfBranches(
  condition: FormulaResult,
  trueValue: FormulaResult,
  falseValue: FormulaResult,
  ctx: EvalContext,
): FormulaResult {
  return liftFormulaResults(
    [condition, trueValue, falseValue],
    ([conditionCell, trueCell, falseCell]) => {
      if (isError(conditionCell)) return conditionCell;
      return isTruthyCellValue(conditionCell, ctx.numeric) ? trueCell : falseCell;
    },
    { propagateErrors: false, resources: ctx.resources },
  );
}

/** One IF decision path for the AST interpreter and prepared executions. */
function executeIfResult(args: readonly {evaluate:()=>FormulaEvaluationResult}[],ctx:EvalContext):FormulaEvaluationResult {
  if(args.length<2||args.length>3)return formulaResult(new SpreadsheetError(ErrorType.VALUE,"IF requires 2 or 3 arguments"));
  const evaluatedCondition=args[0].evaluate().value;
  const condition=isReferenceValue(evaluatedCondition)&&evaluatedCondition.height===1&&evaluatedCondition.width===1
    ? getReferenceTopLeftValue(evaluatedCondition):evaluatedCondition;
  if(isError(condition))return formulaResult(condition);
  if(!isArrayLikeValue(condition))return isTruthyValue(condition,ctx.numeric)?args[1].evaluate():args.length===3?args[2].evaluate():formulaResult(false);
  const yes=args[1].evaluate(),no=args.length===3?args[2].evaluate():formulaResult(false);
  const value=liftIfBranches(condition,yes.value,no.value,ctx);
  if(!yes.hyperlinkTargets&&!no.hyperlinkTargets)return formulaResult(value);
  const height=isArrayLikeValue(value)?value.height:1,width=isArrayLikeValue(value)?value.width:1;
  const hyperlinkTargets=Array.from({length:height},(_,row)=>Array.from({length:width},(_,col)=>{
    const chosen=isTruthyCellValue(getLiftedElement(condition,row,col),ctx.numeric)?yes:no;
    return chosen.hyperlinkTargets?.[isArrayLikeValue(chosen.value)&&chosen.value.height>1?row:0]?.[isArrayLikeValue(chosen.value)&&chosen.value.width>1?col:0]??null;
  }));
  return {kind:"evaluation",value,hyperlinkTargets};
}
function executeIf(args: readonly FormulaCallArgument[],ctx:EvalContext):FormulaResult {
  return formulaValue(executeIfResult(args.map(arg=>({evaluate:()=>formulaResult(arg.evaluate())})),ctx));
}

const ifImplementation: FormulaFunctionDefinition["impl"] = (args, ctx, evaluate) => (
  executeIf(bindAstFormulaArguments(args, ctx, evaluate), ctx)
);

function liftFallbackBranches(
  value: FormulaResult,
  fallback: FormulaResult,
  shouldUseFallback: (value: CellValue) => boolean,
  ctx: EvalContext,
): FormulaResult {
  return liftFormulaResults(
    [value, fallback],
    ([valueCell, fallbackCell]) => (
      shouldUseFallback(valueCell) ? normalizeBlankFallbackCell(fallbackCell) : valueCell
    ),
    { propagateErrors: false, resources: ctx.resources },
  );
}

export const LOGICAL_FUNCTIONS: FormulaFunctionDefinition[] = [
  {id: "let", canonicalName: "LET", category: "logical", impl: evaluateLet, referenceCall: {implementation: evaluateLet, execute: (args, ctx, _evaluate, reference) => evaluateLetResult(args, ctx, reference, reference)}, resultCall:{implementation:evaluateLet,execute:evaluateLetResult}},
  {
    id: "true",
    canonicalName: "TRUE",
    category: "logical",
    impl: (args) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return true;
    },
  },
  {
    id: "false",
    canonicalName: "FALSE",
    category: "logical",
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
    referenceCall: {implementation: ifImplementation, execute: (args, ctx, evaluate, reference) =>
      executeIfResult(args.map((arg, index) => ({evaluate: () => index === 0 ? evaluate(arg, ctx) : reference(arg, ctx)})), ctx)},
    resultCall:{implementation:ifImplementation,execute:(args,ctx,evaluate)=>executeIfResult(args.map(arg=>({evaluate:()=>evaluate(arg,ctx)})),ctx)},
    id: "if",
    canonicalName: "IF",
    category: "logical",
    impl: ifImplementation,
    compiledCall: {implementation: ifImplementation, execute: executeIf},
  },
  {
    id: "iferror",
    canonicalName: "IFERROR",
    category: "logical",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const fallback = evaluate(args[1], ctx);
      return liftFallbackBranches(
        value,
        fallback,
        (valueCell) => isError(valueCell),
        ctx,
      );
    },
  },
  {
    id: "ifna",
    canonicalName: "IFNA",
    category: "logical",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const fallback = evaluate(args[1], ctx);
      return liftFallbackBranches(
        value,
        fallback,
        (valueCell) => isError(valueCell) && valueCell.type === ErrorType.NA,
        ctx,
      );
    },
  },
  {
    id: "and",
    canonicalName: "AND",
    category: "logical",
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
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftFormulaResults([value], ([cell]) => !isTruthyCellValue(cell, ctx.numeric), { resources: ctx.resources });
    },
  },
];
