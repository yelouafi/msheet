import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isTruthyValue } from "../coercion";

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
      return isError(value) ? evaluate(args[1], ctx) : value;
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
      if (isError(value)) return value;
      return !isTruthyValue(value, ctx.numeric);
    },
  },
];
