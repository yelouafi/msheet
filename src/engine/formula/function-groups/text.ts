import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToText } from "../coercion";
import { getCountArg } from "./shared";

function findTextPosition(
  needle: string,
  haystack: string,
  start: number,
  caseSensitive: boolean,
): number | SpreadsheetError {
  if (start < 1 || start > haystack.length + 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (needle === "") return start;

  const source = caseSensitive ? haystack : haystack.toLowerCase();
  const target = caseSensitive ? needle : needle.toLowerCase();
  const index = source.indexOf(target, start - 1);
  return index >= 0 ? index + 1 : new SpreadsheetError(ErrorType.VALUE);
}

function replaceNthOccurrence(
  text: string,
  search: string,
  replacement: string,
  occurrence: number,
): string {
  let fromIndex = 0;
  let matchIndex = -1;

  for (let i = 0; i < occurrence; i++) {
    matchIndex = text.indexOf(search, fromIndex);
    if (matchIndex < 0) return text;
    fromIndex = matchIndex + search.length;
  }

  return text.slice(0, matchIndex) + replacement + text.slice(matchIndex + search.length);
}

function toProperCase(text: string): string {
  return text
    .toLowerCase()
    .replace(/(^|[^\p{L}])(\p{L})/gu, (_match, prefix: string, letter: string) =>
      `${prefix}${letter.toUpperCase()}`,
    );
}

export const TEXT_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "char",
    canonicalName: "CHAR",
    category: "text",
    localizedNames: {
      en: ["CHAR"],
      fr: ["CHAR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      const code = getCountArg(value, ctx);
      if (isError(code)) return code;
      if (code < 1 || code > 65535) return new SpreadsheetError(ErrorType.VALUE);
      return String.fromCharCode(code);
    },
  },
  {
    id: "code",
    canonicalName: "CODE",
    category: "text",
    localizedNames: {
      en: ["CODE"],
      fr: ["CODE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      const text = coerceToText(value, ctx.numeric);
      if (text === "") return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(text.charCodeAt(0));
    },
  },
  {
    id: "concatenate",
    canonicalName: "CONCATENATE",
    category: "text",
    aliases: ["CONCAT"],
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
      if (len < 0) return new SpreadsheetError(ErrorType.VALUE);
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
      if (len < 0) return new SpreadsheetError(ErrorType.VALUE);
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
      if (start < 1 || len < 0) return new SpreadsheetError(ErrorType.VALUE);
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
    id: "clean",
    canonicalName: "CLEAN",
    category: "text",
    localizedNames: {
      en: ["CLEAN"],
      fr: ["CLEAN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return coerceToText(value, ctx.numeric).replace(/[\x00-\x1F]/g, "");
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
      return coerceToText(value, ctx.numeric).trim().replace(/ +/g, " ");
    },
  },
  {
    id: "exact",
    canonicalName: "EXACT",
    category: "text",
    localizedNames: {
      en: ["EXACT"],
      fr: ["EXACT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const left = evaluate(args[0], ctx);
      if (isError(left)) return left;
      const right = evaluate(args[1], ctx);
      if (isError(right)) return right;
      return coerceToText(left, ctx.numeric) === coerceToText(right, ctx.numeric);
    },
  },
  {
    id: "substitute",
    canonicalName: "SUBSTITUTE",
    category: "text",
    localizedNames: {
      en: ["SUBSTITUTE"],
      fr: ["SUBSTITUE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      if (isError(text)) return text;
      const oldText = evaluate(args[1], ctx);
      if (isError(oldText)) return oldText;
      const newText = evaluate(args[2], ctx);
      if (isError(newText)) return newText;
      const sourceText = coerceToText(text, ctx.numeric);
      const searchText = coerceToText(oldText, ctx.numeric);
      const replacementText = coerceToText(newText, ctx.numeric);
      if (searchText === "") return sourceText;
      if (args.length === 3) {
        return sourceText.split(searchText).join(replacementText);
      }
      const occurrence = getCountArg(evaluate(args[3], ctx), ctx);
      if (isError(occurrence)) return occurrence;
      if (occurrence < 1) return new SpreadsheetError(ErrorType.VALUE);
      return replaceNthOccurrence(sourceText, searchText, replacementText, occurrence);
    },
  },
  {
    id: "replace",
    canonicalName: "REPLACE",
    category: "text",
    localizedNames: {
      en: ["REPLACE"],
      fr: ["REMPLACE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 4) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      if (isError(text)) return text;
      const start = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(start)) return start;
      const len = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(len)) return len;
      const newText = evaluate(args[3], ctx);
      if (isError(newText)) return newText;
      if (start < 1 || len < 0) return new SpreadsheetError(ErrorType.VALUE);
      const sourceText = coerceToText(text, ctx.numeric);
      const replacementText = coerceToText(newText, ctx.numeric);
      const startIndex = Math.min(sourceText.length, start - 1);
      return sourceText.slice(0, startIndex) +
        replacementText +
        sourceText.slice(startIndex + len);
    },
  },
  {
    id: "find",
    canonicalName: "FIND",
    category: "text",
    localizedNames: {
      en: ["FIND"],
      fr: ["TROUVE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
      const needle = evaluate(args[0], ctx);
      if (isError(needle)) return needle;
      const haystack = evaluate(args[1], ctx);
      if (isError(haystack)) return haystack;
      const start = args.length === 3
        ? getCountArg(evaluate(args[2], ctx), ctx)
        : 1;
      if (isError(start)) return start;
      const position = findTextPosition(
        coerceToText(needle, ctx.numeric),
        coerceToText(haystack, ctx.numeric),
        start,
        true,
      );
      if (isError(position)) return position;
      return ctx.numeric.fromNumber(position);
    },
  },
  {
    id: "search",
    canonicalName: "SEARCH",
    category: "text",
    localizedNames: {
      en: ["SEARCH"],
      fr: ["CHERCHE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
      const needle = evaluate(args[0], ctx);
      if (isError(needle)) return needle;
      const haystack = evaluate(args[1], ctx);
      if (isError(haystack)) return haystack;
      const start = args.length === 3
        ? getCountArg(evaluate(args[2], ctx), ctx)
        : 1;
      if (isError(start)) return start;
      const position = findTextPosition(
        coerceToText(needle, ctx.numeric),
        coerceToText(haystack, ctx.numeric),
        start,
        false,
      );
      if (isError(position)) return position;
      return ctx.numeric.fromNumber(position);
    },
  },
  {
    id: "proper",
    canonicalName: "PROPER",
    category: "text",
    localizedNames: {
      en: ["PROPER"],
      fr: ["NOMPROPRE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return toProperCase(coerceToText(value, ctx.numeric));
    },
  },
  {
    id: "rept",
    canonicalName: "REPT",
    category: "text",
    localizedNames: {
      en: ["REPT"],
      fr: ["REPT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      const repeatCount = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(repeatCount)) return repeatCount;
      if (repeatCount < 0) return new SpreadsheetError(ErrorType.VALUE);
      const text = coerceToText(value, ctx.numeric);
      if (text.length * repeatCount > 32767) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      return text.repeat(repeatCount);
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
  {
    id: "t",
    canonicalName: "T",
    category: "text",
    localizedNames: {
      en: ["T"],
      fr: ["T"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      return typeof value === "string" ? value : "";
    },
  },
];
