import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isNumericValue } from "../../numeric";
import { liftUnary } from "../array-lifting";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import { getCountArg } from "./shared";

function liftInformationPredicate(
  value: FormulaResult,
  predicate: (value: CellValue) => boolean,
): FormulaResult {
  return liftUnary(value, predicate, { propagateErrors: false });
}

export const INFORMATION_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "n",
    canonicalName: "N",
    category: "information",
    localizedNames: {
      en: ["N"],
      fr: ["N"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      if (typeof value === "number") return ctx.numeric.fromNumber(value);
      if (isNumericValue(value)) return value;
      if (typeof value === "boolean") return ctx.numeric.fromNumber(value ? 1 : 0);
      return ctx.numeric.fromNumber(0);
    },
  },
  {
    id: "na",
    canonicalName: "NA",
    category: "information",
    localizedNames: {
      en: ["NA"],
      fr: ["NA"],
    },
    impl: (args) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return new SpreadsheetError(ErrorType.NA);
    },
  },
  {
    id: "errortype",
    canonicalName: "ERROR.TYPE",
    category: "information",
    localizedNames: {
      en: ["ERROR.TYPE"],
      fr: ["TYPE.ERREUR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const errorCodes: Partial<Record<ErrorType, number>> = {
        [ErrorType.NULL]: 1,
        [ErrorType.DIV0]: 2,
        [ErrorType.VALUE]: 3,
        [ErrorType.REF]: 4,
        [ErrorType.NAME]: 5,
        [ErrorType.NUM]: 6,
        [ErrorType.NA]: 7,
      };
      return liftUnary(value, (cell) => {
        if (!isError(cell)) return new SpreadsheetError(ErrorType.NA);
        const code = errorCodes[cell.type];
        return code === undefined
          ? new SpreadsheetError(ErrorType.NA)
          : ctx.numeric.fromNumber(code);
      }, { propagateErrors: false });
    },
  },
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
      return liftInformationPredicate(value, (cell) => cell === null);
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
      return liftInformationPredicate(
        value,
        (cell) => typeof cell === "number" || isNumericValue(cell),
      );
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
      return liftInformationPredicate(value, (cell) => typeof cell === "string");
    },
  },
  {
    id: "iserror",
    canonicalName: "ISERROR",
    category: "information",
    localizedNames: {
      en: ["ISERROR"],
      fr: ["ESTERREUR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftInformationPredicate(value, (cell) => isError(cell));
    },
  },
  {
    id: "iserr",
    canonicalName: "ISERR",
    category: "information",
    localizedNames: {
      en: ["ISERR"],
      fr: ["ESTERR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftInformationPredicate(
        value,
        (cell) => isError(cell) && cell.type !== ErrorType.NA,
      );
    },
  },
  {
    id: "isna",
    canonicalName: "ISNA",
    category: "information",
    localizedNames: {
      en: ["ISNA"],
      fr: ["ESTNA"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftInformationPredicate(
        value,
        (cell) => isError(cell) && cell.type === ErrorType.NA,
      );
    },
  },
  {
    id: "islogical",
    canonicalName: "ISLOGICAL",
    category: "information",
    localizedNames: {
      en: ["ISLOGICAL"],
      fr: ["ESTLOGIQUE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftInformationPredicate(value, (cell) => typeof cell === "boolean");
    },
  },
  {
    id: "iseven",
    canonicalName: "ISEVEN",
    category: "information",
    localizedNames: {
      en: ["ISEVEN"],
      fr: ["EST.PAIR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(value)) return value;
      return value % 2 === 0;
    },
  },
  {
    id: "isodd",
    canonicalName: "ISODD",
    category: "information",
    localizedNames: {
      en: ["ISODD"],
      fr: ["EST.IMPAIR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(value)) return value;
      return Math.abs(value % 2) === 1;
    },
  },
  {
    id: "isnontext",
    canonicalName: "ISNONTEXT",
    category: "information",
    localizedNames: {
      en: ["ISNONTEXT"],
      fr: ["ESTNONTEXTE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftInformationPredicate(value, (cell) => typeof cell !== "string");
    },
  },
  {
    id: "type",
    canonicalName: "TYPE",
    category: "information",
    localizedNames: {
      en: ["TYPE"],
      fr: ["TYPE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args[0].type === "range") return ctx.numeric.fromNumber(64);
      const value = evaluate(args[0], ctx);
      if (isArrayLikeValue(value)) return ctx.numeric.fromNumber(64);
      if (isError(value)) return ctx.numeric.fromNumber(16);
      if (typeof value === "string") return ctx.numeric.fromNumber(2);
      if (typeof value === "boolean") return ctx.numeric.fromNumber(4);
      return ctx.numeric.fromNumber(1);
    },
  },
];
