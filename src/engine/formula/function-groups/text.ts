import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftBinary, liftTernary, liftUnary } from "../array-lifting";
import { coerceScalarToNumeric, coerceScalarToText, coerceToText } from "../coercion";
import type { EvalContext } from "../evaluator";
import type { FormulaResult } from "../reference-value";
import { getCountArg } from "./shared";

const MAX_ROMAN_INPUT_LENGTH = 255;
const ROMAN_SYMBOL_VALUES: Readonly<Record<string, number>> = {
  I: 1,
  V: 5,
  X: 10,
  L: 50,
  C: 100,
  D: 500,
  M: 1000,
};

const ROMAN_TOKENS = [
  { value: 1000, symbol: "M", minForm: 0 },
  { value: 999, symbol: "IM", minForm: 4 },
  { value: 995, symbol: "VM", minForm: 3 },
  { value: 990, symbol: "XM", minForm: 2 },
  { value: 950, symbol: "LM", minForm: 1 },
  { value: 900, symbol: "CM", minForm: 0 },
  { value: 500, symbol: "D", minForm: 0 },
  { value: 499, symbol: "ID", minForm: 4 },
  { value: 495, symbol: "VD", minForm: 3 },
  { value: 490, symbol: "XD", minForm: 2 },
  { value: 450, symbol: "LD", minForm: 1 },
  { value: 400, symbol: "CD", minForm: 0 },
  { value: 100, symbol: "C", minForm: 0 },
  { value: 99, symbol: "IC", minForm: 2 },
  { value: 95, symbol: "VC", minForm: 1 },
  { value: 90, symbol: "XC", minForm: 0 },
  { value: 50, symbol: "L", minForm: 0 },
  { value: 49, symbol: "IL", minForm: 2 },
  { value: 45, symbol: "VL", minForm: 1 },
  { value: 40, symbol: "XL", minForm: 0 },
  { value: 10, symbol: "X", minForm: 0 },
  { value: 9, symbol: "IX", minForm: 0 },
  { value: 5, symbol: "V", minForm: 0 },
  { value: 4, symbol: "IV", minForm: 0 },
  { value: 1, symbol: "I", minForm: 0 },
] as const;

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

function getRomanFormArg(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  if (typeof value === "boolean") {
    return value ? 0 : 4;
  }
  const form = getCountArg(value, ctx);
  if (isError(form)) return form;
  if (form < 0 || form > 4) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return form;
}

function encodeRomanNumber(value: number, form: number): string {
  if (value === 0) return "";

  const tokens = ROMAN_TOKENS.filter((token) => token.minForm <= form);
  const best: string[] = Array(value + 1).fill("");
  const reachable: boolean[] = Array(value + 1).fill(false);
  reachable[0] = true;

  for (let amount = 1; amount <= value; amount += 1) {
    let bestCandidate: string | null = null;
    for (const token of tokens) {
      if (token.value > amount || !reachable[amount - token.value]) continue;
      const candidate = token.symbol + best[amount - token.value];
      if (bestCandidate === null || candidate.length < bestCandidate.length) {
        bestCandidate = candidate;
      }
    }
    if (bestCandidate !== null) {
      best[amount] = bestCandidate;
      reachable[amount] = true;
    }
  }

  return best[value];
}

function decodeRomanNumber(text: string): number | SpreadsheetError {
  const trimmed = text.trim();
  if (trimmed.length === 0) return 0;
  if (trimmed.length > MAX_ROMAN_INPUT_LENGTH) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const sign = trimmed.startsWith("-") ? -1 : 1;
  const raw = sign < 0 ? trimmed.slice(1) : trimmed;
  if (raw.length === 0 || !/^[IVXLCDM]+$/i.test(raw)) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const normalized = raw.toUpperCase();
  let total = 0;
  for (let index = 0; index < normalized.length; index += 1) {
    const current = ROMAN_SYMBOL_VALUES[normalized[index] as keyof typeof ROMAN_SYMBOL_VALUES];
    const next = index + 1 < normalized.length
      ? ROMAN_SYMBOL_VALUES[normalized[index + 1] as keyof typeof ROMAN_SYMBOL_VALUES]
      : 0;
    total += current < next ? -current : current;
  }

  return sign * total;
}

function getLiftedCountArg(
  value: CellValue,
  ctx: EvalContext,
): number | SpreadsheetError {
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return Math.trunc(ctx.numeric.toApproxNumber(numeric));
}

function liftTextUnary(
  value: FormulaResult,
  ctx: EvalContext,
  mapText: (text: string) => CellValue,
): FormulaResult {
  return liftUnary(value, (cell) => mapText(coerceScalarToText(cell, ctx.numeric)));
}

function liftFindLike(
  needle: FormulaResult,
  haystack: FormulaResult,
  start: FormulaResult,
  ctx: EvalContext,
  caseSensitive: boolean,
): FormulaResult {
  return liftTernary(needle, haystack, start, (needleCell, haystackCell, startCell) => {
    const startIndex = getLiftedCountArg(startCell, ctx);
    if (isError(startIndex)) return startIndex;

    const position = findTextPosition(
      coerceScalarToText(needleCell, ctx.numeric),
      coerceScalarToText(haystackCell, ctx.numeric),
      startIndex,
      caseSensitive,
    );
    if (isError(position)) return position;
    return ctx.numeric.fromNumber(position);
  });
}

export const TEXT_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "arabic",
    canonicalName: "ARABIC",
    category: "text",
    localizedNames: {
      en: ["ARABIC"],
      fr: ["CHIFFRE.ARABE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      if (typeof value !== "string") return new SpreadsheetError(ErrorType.VALUE);

      const decoded = decodeRomanNumber(value);
      if (isError(decoded)) return decoded;
      return ctx.numeric.fromNumber(decoded);
    },
  },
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
      return liftTextUnary(
        value,
        ctx,
        (text) => ctx.numeric.fromNumber(text.length),
      );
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
      return liftTextUnary(
        value,
        ctx,
        (text) => text.replace(/[\x00-\x1F]/g, ""),
      );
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
      return liftTextUnary(
        value,
        ctx,
        (text) => text.trim().replace(/ +/g, " "),
      );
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
      const right = evaluate(args[1], ctx);
      return liftBinary(
        left,
        right,
        (leftCell, rightCell) =>
          coerceScalarToText(leftCell, ctx.numeric) === coerceScalarToText(rightCell, ctx.numeric),
      );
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
      const haystack = evaluate(args[1], ctx);
      if (args.length === 2) {
        return liftFindLike(needle, haystack, ctx.numeric.fromNumber(1), ctx, true);
      }
      const startValue = evaluate(args[2], ctx);
      return liftFindLike(
        needle,
        haystack,
        startValue,
        ctx,
        true,
      );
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
      const haystack = evaluate(args[1], ctx);
      if (args.length === 2) {
        return liftFindLike(needle, haystack, ctx.numeric.fromNumber(1), ctx, false);
      }
      const startValue = evaluate(args[2], ctx);
      return liftFindLike(
        needle,
        haystack,
        startValue,
        ctx,
        false,
      );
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
      return liftTextUnary(value, ctx, (text) => text.toUpperCase());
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
      return liftTextUnary(value, ctx, (text) => text.toLowerCase());
    },
  },
  {
    id: "roman",
    canonicalName: "ROMAN",
    category: "text",
    localizedNames: {
      en: ["ROMAN"],
      fr: ["ROMAIN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(number)) return number;
      const form = args.length === 2
        ? getRomanFormArg(evaluate(args[1], ctx), ctx)
        : 0;
      if (isError(form)) return form;
      if (number < 0 || number > 3999) return new SpreadsheetError(ErrorType.VALUE);
      return encodeRomanNumber(number, form);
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
