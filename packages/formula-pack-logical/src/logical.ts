import { compareScalarValues } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaCallArgument, FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { coerceScalarToLogical, coerceToLogical } from "@msheet/formula/coercion";
import { bindAstFormulaArguments, liftFormulaResults } from "@msheet/formula/function-runner";
import { isArrayLikeValue, isReferenceValue, materializeFormulaResult, type FormulaResult } from "@msheet/formula/reference-value";
import type { CellValue } from "@msheet/core/types";
import { extractLambdaDefinition } from "@msheet/formula/lambda";
import {evaluateLet,evaluateLetResult} from "./let";
import {formulaValue,formulaResult,type FormulaEvaluationResult} from "@msheet/formula/reference-value";
import {getLiftedElement} from "@msheet/formula/array-lifting";

function normalizeBlankFallbackCell(value: CellValue): CellValue {
  return value === null ? "" : value;
}

/** References and arrays skip text; evaluated scalars accept logical text only. */
function collectLogicals(value: FormulaResult): boolean[] | SpreadsheetError {
  if (isReferenceValue(value) || isArrayLikeValue(value)) {
    const found: boolean[] = [];
    for (const row of value.values) {
      for (const cell of row) {
        if (cell === null || typeof cell === "string") continue;
        const logical = coerceScalarToLogical(cell);
        if (isError(logical)) return logical;
        found.push(logical);
      }
    }
    return found;
  }
  const logical = coerceScalarToLogical(value);
  // Nonlogical scalar text is ignored, but a scalar error still propagates.
  if (typeof value === "string" && isError(logical)) return [];
  return isError(logical) ? logical : [logical];
}

/** Reference intent must reach nested INDEX/INDIRECT/LET and defined names. */
function defineAggregateLogical(name: "AND" | "OR" | "XOR"): FormulaFunctionDefinition {
  const impl: FormulaFunctionDefinition["impl"] = (args, ctx, evaluate) => {
    if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE, `${name} requires at least one argument`);
    let foundAny = false, truthyCount = 0;
    for (const arg of args) {
      const logicals = collectLogicals(evaluate(arg, ctx));
      if (isError(logicals)) return logicals;
      for (const logical of logicals) {
        foundAny = true;
        if (name === "AND" && !logical) return false;
        if (name === "OR" && logical) return true;
        if (logical) truthyCount++;
      }
    }
    if (!foundAny) return new SpreadsheetError(ErrorType.VALUE, `${name} found no logical values`);
    return name === "AND" || (name === "XOR" && truthyCount % 2 === 1);
  };
  return {id: name.toLowerCase(), canonicalName: name, category: "logical", impl,
    referenceCall: {implementation: impl, execute: (args, ctx, _evaluate, reference) =>
      formulaResult(impl(args, ctx, (arg, local) => formulaValue(reference(arg, local))))},
    resultCall: {implementation: impl, execute: (args, ctx, evaluate, reference) =>
      formulaResult(impl(args, ctx, (arg, local) => formulaValue((reference ?? evaluate)(arg, local))))},
  };
}

function switchValuesAreEqual(left: FormulaResult, right: FormulaResult, ctx: EvalContext): boolean {
  // Unlike =, SWITCH treats a blank reference as numeric zero even against text/logicals.
  const leftScalar = materializeFormulaResult(left), rightScalar = materializeFormulaResult(right);
  return compareScalarValues("=", leftScalar ?? ctx.numeric.fromNumber(0), rightScalar ?? ctx.numeric.fromNumber(0), ctx) === true;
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
        const logical = coerceScalarToLogical(conditionCells[index]);
        if (isError(logical)) return logical;
        if (logical) {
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
        if (switchValuesAreEqual(expressionCell, caseCell, ctx)) {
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
      const logical = coerceScalarToLogical(conditionCell);
      return isError(logical) ? logical : logical ? trueCell : falseCell;
    },
    { propagateErrors: false, resources: ctx.resources },
  );
}

/** One IF decision path for the AST interpreter and prepared executions. */
function executeIfResult(args: readonly {evaluate:()=>FormulaEvaluationResult}[],ctx:EvalContext):FormulaEvaluationResult {
  if(args.length<2||args.length>3)return formulaResult(new SpreadsheetError(ErrorType.VALUE,"IF requires 2 or 3 arguments"));
  const evaluatedCondition=args[0].evaluate().value;
  const condition = evaluatedCondition;
  const scalarCondition = !isArrayLikeValue(condition)
    || (isReferenceValue(condition) && condition.height === 1 && condition.width === 1);
  if(scalarCondition) {
    const logical = coerceToLogical(condition);
    if (isError(logical)) return formulaResult(logical);
    return logical ? args[1].evaluate() : args.length===3 ? args[2].evaluate() : formulaResult(false);
  }
  const yes=args[1].evaluate(),no=args.length===3?args[2].evaluate():formulaResult(false);
  const value=liftIfBranches(condition,yes.value,no.value,ctx);
  if(!yes.hyperlinkTargets&&!no.hyperlinkTargets)return formulaResult(value);
  const height=isArrayLikeValue(value)?value.height:1,width=isArrayLikeValue(value)?value.width:1;
  const hyperlinkTargets=Array.from({length:height},(_,row)=>Array.from({length:width},(_,col)=>{
    const logical = coerceScalarToLogical(getLiftedElement(condition,row,col));
    if (isError(logical)) return null;
    const chosen = logical ? yes : no;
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
  defineAggregateLogical("AND"),
  defineAggregateLogical("XOR"),
  defineAggregateLogical("OR"),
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
        const logical = coerceToLogical(condition);
        if (isError(logical)) return logical;
        if (logical) {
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
        if (switchValuesAreEqual(expression, caseValue, ctx)) {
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
      return liftFormulaResults([value], ([cell]) => {
        const logical = coerceScalarToLogical(cell);
        return isError(logical) ? logical : !logical;
      }, { resources: ctx.resources });
    },
  },
];
