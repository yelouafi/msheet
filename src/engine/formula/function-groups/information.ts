import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isNumericValue } from "../../numeric";

export const INFORMATION_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "isblank",
    canonicalName: "ISBLANK",
    category: "information",
    localizedNames: {
      en: ["ISBLANK"],
      fr: ["ESTVIDE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return !isError(value) && value === null;
    },
  },
  {
    id: "isnumber",
    canonicalName: "ISNUMBER",
    category: "information",
    localizedNames: {
      en: ["ISNUMBER"],
      fr: ["ESTNUM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return !isError(value) && (typeof value === "number" || isNumericValue(value));
    },
  },
  {
    id: "istext",
    canonicalName: "ISTEXT",
    category: "information",
    localizedNames: {
      en: ["ISTEXT"],
      fr: ["ESTTEXTE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return !isError(value) && typeof value === "string";
    },
  },
];
