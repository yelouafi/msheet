import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric } from "../coercion";
import { getCountArg } from "./shared";

export const MATH_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "abs",
    canonicalName: "ABS",
    category: "math",
    localizedNames: {
      en: ["ABS"],
      fr: ["ABS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(value)) return value;
      return ctx.numeric.abs(value);
    },
  },
  {
    id: "round",
    canonicalName: "ROUND",
    category: "math",
    localizedNames: {
      en: ["ROUND"],
      fr: ["ARRONDI"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(value)) return value;
      const digits = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 0;
      if (isError(digits)) return digits;
      return ctx.numeric.round(value, digits);
    },
  },
  {
    id: "int",
    canonicalName: "INT",
    category: "math",
    localizedNames: {
      en: ["INT"],
      fr: ["ENT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(value)) return value;
      return ctx.numeric.floor(value);
    },
  },
  {
    id: "mod",
    canonicalName: "MOD",
    category: "math",
    localizedNames: {
      en: ["MOD"],
      fr: ["MOD"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const dividend = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(dividend)) return dividend;
      const divisor = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
      if (isError(divisor)) return divisor;
      if (ctx.numeric.isZero(divisor)) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.mod(dividend, divisor);
    },
  },
  {
    id: "power",
    canonicalName: "POWER",
    category: "math",
    localizedNames: {
      en: ["POWER"],
      fr: ["PUISSANCE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const base = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(base)) return base;
      const exp = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
      if (isError(exp)) return exp;
      return ctx.numeric.pow(base, exp);
    },
  },
];
