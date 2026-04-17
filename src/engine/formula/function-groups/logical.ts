import type { FormulaFunctionDefinition } from "../function-definition";
import type { EvalContext } from "../evaluator";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftBinary, liftTernary, liftUnary } from "../array-lifting";
import { coerceToNumeric, coerceToText, isTruthyCellValue, isTruthyValue } from "../coercion";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import { extractLambdaDefinition } from "../lambda";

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
        (valueCell, fallbackCell) => isError(valueCell) ? fallbackCell : valueCell,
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
          isError(valueCell) && valueCell.type === ErrorType.NA ? fallbackCell : valueCell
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
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        if (isError(value)) return value;
        if (!isTruthyValue(value, ctx.numeric)) return false;
      }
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
      let truthyCount = 0;
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        if (isError(value)) return value;
        if (isTruthyValue(value, ctx.numeric)) {
          truthyCount += 1;
        }
      }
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
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        if (isError(value)) return value;
        if (isTruthyValue(value, ctx.numeric)) return true;
      }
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

      for (let index = 0; index < args.length; index += 2) {
        const condition = evaluate(args[index], ctx);
        if (isError(condition)) return condition;
        if (isTruthyValue(condition, ctx.numeric)) {
          return evaluate(args[index + 1], ctx);
        }
      }

      return new SpreadsheetError(ErrorType.NA, "IFS did not find a matching condition");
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

      for (let index = 1; index < pairEnd; index += 2) {
        const caseValue = evaluate(args[index], ctx);
        if (isError(caseValue)) return caseValue;
        if (valuesAreEqual(expression, caseValue, ctx)) {
          return evaluate(args[index + 1], ctx);
        }
      }

      if (hasDefault) {
        return evaluate(args[defaultIndex], ctx);
      }

      return new SpreadsheetError(ErrorType.NA, "SWITCH did not find a matching case");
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
