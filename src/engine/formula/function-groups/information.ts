import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isNumericValue } from "../../numeric";
import { getCountArg } from "./shared";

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
      return isError(evaluate(args[0], ctx));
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
      return isError(value) && value.type !== ErrorType.NA;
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
      return isError(value) && value.type === ErrorType.NA;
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
      return typeof evaluate(args[0], ctx) === "boolean";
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
      return typeof evaluate(args[0], ctx) !== "string";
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
      if (isError(value)) return ctx.numeric.fromNumber(16);
      if (typeof value === "string") return ctx.numeric.fromNumber(2);
      if (typeof value === "boolean") return ctx.numeric.fromNumber(4);
      return ctx.numeric.fromNumber(1);
    },
  },
];
