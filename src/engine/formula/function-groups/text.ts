import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToText } from "../coercion";
import { getCountArg } from "./shared";

export const TEXT_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "concatenate",
    canonicalName: "CONCATENATE",
    category: "text",
    localizedNames: {
      en: ["CONCATENATE"],
      fr: ["CONCATENER"],
    },
    impl: (args, ctx, evaluate) => {
      let result = "";
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        if (isError(value)) return value;
        result += coerceToText(value, ctx.numeric);
      }
      return result;
    },
  },
  {
    id: "left",
    canonicalName: "LEFT",
    category: "text",
    localizedNames: {
      en: ["LEFT"],
      fr: ["GAUCHE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      if (isError(text)) return text;
      const len = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 1;
      if (isError(len)) return len;
      return coerceToText(text, ctx.numeric).slice(0, len);
    },
  },
  {
    id: "right",
    canonicalName: "RIGHT",
    category: "text",
    localizedNames: {
      en: ["RIGHT"],
      fr: ["DROITE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      if (isError(text)) return text;
      const len = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 1;
      if (isError(len)) return len;
      const stringValue = coerceToText(text, ctx.numeric);
      return stringValue.slice(Math.max(0, stringValue.length - len));
    },
  },
  {
    id: "mid",
    canonicalName: "MID",
    category: "text",
    localizedNames: {
      en: ["MID"],
      fr: ["STXT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      if (isError(text)) return text;
      const start = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(start)) return start;
      const len = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(len)) return len;
      return coerceToText(text, ctx.numeric).slice(start - 1, start - 1 + len);
    },
  },
  {
    id: "len",
    canonicalName: "LEN",
    category: "text",
    localizedNames: {
      en: ["LEN"],
      fr: ["NBCAR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return ctx.numeric.fromNumber(coerceToText(value, ctx.numeric).length);
    },
  },
  {
    id: "trim",
    canonicalName: "TRIM",
    category: "text",
    localizedNames: {
      en: ["TRIM"],
      fr: ["SUPPRESPACE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return coerceToText(value, ctx.numeric).trim();
    },
  },
  {
    id: "upper",
    canonicalName: "UPPER",
    category: "text",
    localizedNames: {
      en: ["UPPER"],
      fr: ["MAJUSCULE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return coerceToText(value, ctx.numeric).toUpperCase();
    },
  },
  {
    id: "lower",
    canonicalName: "LOWER",
    category: "text",
    localizedNames: {
      en: ["LOWER"],
      fr: ["MINUSCULE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return coerceToText(value, ctx.numeric).toLowerCase();
    },
  },
];
