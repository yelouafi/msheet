import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftBinary, liftQuaternary, liftTernary, liftUnary } from "../array-lifting";
import { coerceScalarToNumeric, coerceScalarToText } from "../coercion";
import type { EvalContext } from "../evaluator";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import { getCountArg } from "./shared";

const MAX_CONCAT_RESULT_LENGTH = 32767;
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

function getLiftedRomanFormArg(
  value: CellValue,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (typeof value === "boolean") {
    return value ? 0 : 4;
  }
  const form = getLiftedCountArg(value, ctx);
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

function flattenTextResult(
  value: FormulaResult,
  ctx: EvalContext,
): string | SpreadsheetError {
  const parts: string[] = [];
  let length = 0;
  const pushText = (text: string): SpreadsheetError | null => {
    length += text.length;
    if (length > MAX_CONCAT_RESULT_LENGTH) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    parts.push(text);
    return null;
  };

  if (isArrayLikeValue(value)) {
    for (const row of value.values) {
      for (const cell of row) {
        if (isError(cell)) return cell;
        const lengthError = pushText(coerceScalarToText(cell, ctx.numeric));
        if (lengthError) return lengthError;
      }
    }
    return parts.join("");
  }

  if (isError(value)) return value;
  const lengthError = pushText(coerceScalarToText(value, ctx.numeric));
  if (lengthError) return lengthError;
  return parts.join("");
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

function liftTextWithCount(
  text: FormulaResult,
  count: FormulaResult,
  ctx: EvalContext,
  mapText: (text: string, count: number) => CellValue,
): FormulaResult {
  return liftBinary(text, count, (textCell, countCell) => {
    const countArg = getLiftedCountArg(countCell, ctx);
    if (isError(countArg)) return countArg;
    return mapText(coerceScalarToText(textCell, ctx.numeric), countArg);
  });
}

function liftTextWithTwoCounts(
  text: FormulaResult,
  firstCount: FormulaResult,
  secondCount: FormulaResult,
  ctx: EvalContext,
  mapText: (text: string, firstCount: number, secondCount: number) => CellValue,
): FormulaResult {
  return liftTernary(text, firstCount, secondCount, (textCell, firstCountCell, secondCountCell) => {
    const startArg = getLiftedCountArg(firstCountCell, ctx);
    if (isError(startArg)) return startArg;
    const lengthArg = getLiftedCountArg(secondCountCell, ctx);
    if (isError(lengthArg)) return lengthArg;
    return mapText(coerceScalarToText(textCell, ctx.numeric), startArg, lengthArg);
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
      return liftUnary(value, (cell) => {
        if (typeof cell !== "string") return new SpreadsheetError(ErrorType.VALUE);
        const decoded = decodeRomanNumber(cell);
        if (isError(decoded)) return decoded;
        return ctx.numeric.fromNumber(decoded);
      });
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
      return liftUnary(value, (cell) => {
        const code = getLiftedCountArg(cell, ctx);
        if (isError(code)) return code;
        if (code < 1 || code > 65535) return new SpreadsheetError(ErrorType.VALUE);
        return String.fromCharCode(code);
      });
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
      return liftUnary(value, (cell) => {
        const text = coerceScalarToText(cell, ctx.numeric);
        if (text === "") return new SpreadsheetError(ErrorType.VALUE);
        return ctx.numeric.fromNumber(text.charCodeAt(0));
      });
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
      const parts: string[] = [];
      for (const arg of args) {
        const value = evaluate(arg, ctx);
        const flattened = flattenTextResult(value, ctx);
        if (isError(flattened)) return flattened;
        parts.push(flattened);
      }
      const result = parts.join("");
      return result.length > MAX_CONCAT_RESULT_LENGTH
        ? new SpreadsheetError(ErrorType.VALUE)
        : result;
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
      const len = args.length === 2 ? evaluate(args[1], ctx) : ctx.numeric.fromNumber(1);
      return liftTextWithCount(text, len, ctx, (sourceText, count) => {
        if (count < 0) return new SpreadsheetError(ErrorType.VALUE);
        return sourceText.slice(0, count);
      });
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
      const len = args.length === 2 ? evaluate(args[1], ctx) : ctx.numeric.fromNumber(1);
      return liftTextWithCount(text, len, ctx, (sourceText, count) => {
        if (count < 0) return new SpreadsheetError(ErrorType.VALUE);
        return sourceText.slice(Math.max(0, sourceText.length - count));
      });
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
      const start = evaluate(args[1], ctx);
      const len = evaluate(args[2], ctx);
      return liftTextWithTwoCounts(text, start, len, ctx, (sourceText, startIndex, count) => {
        if (startIndex < 1 || count < 0) return new SpreadsheetError(ErrorType.VALUE);
        return sourceText.slice(startIndex - 1, startIndex - 1 + count);
      });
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
      const oldText = evaluate(args[1], ctx);
      const newText = evaluate(args[2], ctx);
      if (args.length === 3) {
        return liftTernary(text, oldText, newText, (textCell, oldTextCell, newTextCell) => {
          const sourceText = coerceScalarToText(textCell, ctx.numeric);
          const searchText = coerceScalarToText(oldTextCell, ctx.numeric);
          const replacementText = coerceScalarToText(newTextCell, ctx.numeric);
          if (searchText === "") return sourceText;
          return sourceText.split(searchText).join(replacementText);
        });
      }
      const occurrence = evaluate(args[3], ctx);
      return liftQuaternary(
        text,
        oldText,
        newText,
        occurrence,
        (textCell, oldTextCell, newTextCell, occurrenceCell) => {
          const sourceText = coerceScalarToText(textCell, ctx.numeric);
          const searchText = coerceScalarToText(oldTextCell, ctx.numeric);
          const replacementText = coerceScalarToText(newTextCell, ctx.numeric);
          if (searchText === "") return sourceText;
          const occurrenceNumber = getLiftedCountArg(occurrenceCell, ctx);
          if (isError(occurrenceNumber)) return occurrenceNumber;
          if (occurrenceNumber < 1) return new SpreadsheetError(ErrorType.VALUE);
          return replaceNthOccurrence(sourceText, searchText, replacementText, occurrenceNumber);
        },
      );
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
      const start = evaluate(args[1], ctx);
      const len = evaluate(args[2], ctx);
      const newText = evaluate(args[3], ctx);
      return liftQuaternary(text, start, len, newText, (textCell, startCell, lenCell, newTextCell) => {
        const startIndex = getLiftedCountArg(startCell, ctx);
        if (isError(startIndex)) return startIndex;
        const length = getLiftedCountArg(lenCell, ctx);
        if (isError(length)) return length;
        if (startIndex < 1 || length < 0) return new SpreadsheetError(ErrorType.VALUE);
        const sourceText = coerceScalarToText(textCell, ctx.numeric);
        const replacementText = coerceScalarToText(newTextCell, ctx.numeric);
        const sourceStartIndex = Math.min(sourceText.length, startIndex - 1);
        return sourceText.slice(0, sourceStartIndex) +
          replacementText +
          sourceText.slice(sourceStartIndex + length);
      });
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
      return liftTextUnary(value, ctx, toProperCase);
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
      const repeatCount = evaluate(args[1], ctx);
      return liftTextWithCount(value, repeatCount, ctx, (text, count) => {
        if (count < 0) return new SpreadsheetError(ErrorType.VALUE);
        if (text.length * count > 32767) {
          return new SpreadsheetError(ErrorType.VALUE);
        }
        return text.repeat(count);
      });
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
      const number = evaluate(args[0], ctx);
      const form = args.length === 2 ? evaluate(args[1], ctx) : 0;
      return liftBinary(number, form, (numberCell, formCell) => {
        const numericValue = getLiftedCountArg(numberCell, ctx);
        if (isError(numericValue)) return numericValue;
        const formValue = getLiftedRomanFormArg(formCell, ctx);
        if (isError(formValue)) return formValue;
        if (numericValue < 0 || numericValue > 3999) return new SpreadsheetError(ErrorType.VALUE);
        return encodeRomanNumber(numericValue, formValue);
      });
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
      return liftUnary(value, (cell) => typeof cell === "string" ? cell : "");
    },
  },
];
