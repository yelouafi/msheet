import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import {
  createLiftedArrayValue,
  getLiftedElement,
  liftBinary,
  liftQuaternary,
  liftTernary,
  liftUnary,
  resolveArrayLiftShape,
} from "../array-lifting";
import { coerceScalarToNumeric, coerceScalarToText, coerceToNumeric, coerceToText } from "../coercion";
import type { EvalContext } from "../evaluator";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";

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

type SearchPatternToken =
  | { kind: "literal"; value: string }
  | { kind: "single" }
  | { kind: "star" };

function splitExcelChars(text: string): string[] {
  return Array.from(text);
}

function normalizeExcelChar(char: string, caseSensitive: boolean): string {
  return caseSensitive ? char : char.toLowerCase();
}

function sliceExcelText(text: string, start: number, end?: number): string {
  return splitExcelChars(text).slice(start, end).join("");
}

function findTextPosition(
  needle: string,
  haystack: string,
  start: number,
  caseSensitive: boolean,
): number | SpreadsheetError {
  const haystackChars = splitExcelChars(haystack).map((char) =>
    normalizeExcelChar(char, caseSensitive),
  );
  const needleChars = splitExcelChars(needle).map((char) =>
    normalizeExcelChar(char, caseSensitive),
  );

  if (start < 1 || start > haystackChars.length + 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (needleChars.length === 0) return start;

  outer: for (
    let haystackIndex = start - 1;
    haystackIndex + needleChars.length <= haystackChars.length;
    haystackIndex += 1
  ) {
    for (let needleIndex = 0; needleIndex < needleChars.length; needleIndex += 1) {
      if (haystackChars[haystackIndex + needleIndex] !== needleChars[needleIndex]) {
        continue outer;
      }
    }
    return haystackIndex + 1;
  }

  return new SpreadsheetError(ErrorType.VALUE);
}

function searchPatternToTokens(pattern: string): SearchPatternToken[] {
  const chars = splitExcelChars(pattern);
  const tokens: SearchPatternToken[] = [];

  for (let index = 0; index < chars.length; index += 1) {
    const char = chars[index];
    if (char === "~" && index + 1 < chars.length) {
      tokens.push({
        kind: "literal",
        value: normalizeExcelChar(chars[index + 1], false),
      });
      index += 1;
      continue;
    }
    if (char === "?") {
      tokens.push({ kind: "single" });
      continue;
    }
    if (char === "*") {
      tokens.push({ kind: "star" });
      continue;
    }
    tokens.push({
      kind: "literal",
      value: normalizeExcelChar(char, false),
    });
  }

  return tokens;
}

function matchSearchPatternAt(
  tokens: SearchPatternToken[],
  haystackChars: string[],
  tokenIndex: number,
  haystackIndex: number,
  memo: Map<string, boolean>,
): boolean {
  const memoKey = `${tokenIndex}:${haystackIndex}`;
  const cached = memo.get(memoKey);
  if (cached !== undefined) return cached;

  if (tokenIndex >= tokens.length) {
    memo.set(memoKey, true);
    return true;
  }

  const token = tokens[tokenIndex];
  let matched = false;

  if (token.kind === "literal") {
    matched = haystackIndex < haystackChars.length &&
      haystackChars[haystackIndex] === token.value &&
      matchSearchPatternAt(tokens, haystackChars, tokenIndex + 1, haystackIndex + 1, memo);
  } else if (token.kind === "single") {
    matched = haystackIndex < haystackChars.length &&
      matchSearchPatternAt(tokens, haystackChars, tokenIndex + 1, haystackIndex + 1, memo);
  } else {
    for (let nextIndex = haystackIndex; nextIndex <= haystackChars.length; nextIndex += 1) {
      if (matchSearchPatternAt(tokens, haystackChars, tokenIndex + 1, nextIndex, memo)) {
        matched = true;
        break;
      }
    }
  }

  memo.set(memoKey, matched);
  return matched;
}

function findTextPositionSearch(
  needle: string,
  haystack: string,
  start: number,
): number | SpreadsheetError {
  const haystackChars = splitExcelChars(haystack).map((char) =>
    normalizeExcelChar(char, false),
  );
  if (start < 1 || start > haystackChars.length + 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (needle === "") return start;

  const tokens = searchPatternToTokens(needle);
  for (let haystackIndex = start - 1; haystackIndex <= haystackChars.length; haystackIndex += 1) {
    if (
      matchSearchPatternAt(
        tokens,
        haystackChars,
        0,
        haystackIndex,
        new Map<string, boolean>(),
      )
    ) {
      return haystackIndex + 1;
    }
  }

  return new SpreadsheetError(ErrorType.VALUE);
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

/**
 * Converts a single scalar CellValue to its VALUETOTEXT representation.
 * format=0 (concise): numbers/booleans/errors formatted normally, text as-is.
 * format=1 (strict): same, but text strings are wrapped in double-quotes with
 *   internal double-quotes doubled.
 */
function scalarToValueText(value: CellValue, strict: boolean, ctx: EvalContext): string {
  if (value === null) return "";
  if (isError(value)) return value.type;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string") {
    if (!strict) return value;
    return `"${value.replace(/"/g, '""')}"`;
  }
  // number or NumericValue
  return ctx.numeric.toCanonicalString(
    typeof value === "number" ? ctx.numeric.fromNumber(value) : value,
  );
}

function scalarToValueTextResult(
  value: CellValue,
  strict: boolean,
  ctx: EvalContext,
): CellValue {
  if (strict && isError(value)) return value;
  return scalarToValueText(value, strict, ctx);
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

function pushTextJoinPart(
  parts: string[],
  text: string,
  delimiter: string,
  ignoreEmpty: boolean,
): SpreadsheetError | null {
  if (ignoreEmpty && text === "") return null;
  parts.push(text);
  const totalLength = parts.reduce(
    (length, part, index) => length + part.length + (index > 0 ? delimiter.length : 0),
    0,
  );
  if (totalLength > MAX_CONCAT_RESULT_LENGTH) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return null;
}

function appendTextJoinValue(
  parts: string[],
  value: FormulaResult,
  delimiter: string,
  ignoreEmpty: boolean,
  ctx: EvalContext,
): SpreadsheetError | null {
  if (isArrayLikeValue(value)) {
    for (const row of value.values) {
      for (const cell of row) {
        if (isError(cell)) return cell;
        const lengthError = pushTextJoinPart(
          parts,
          coerceScalarToText(cell, ctx.numeric),
          delimiter,
          ignoreEmpty,
        );
        if (lengthError) return lengthError;
      }
    }
    return null;
  }

  if (isError(value)) return value;
  return pushTextJoinPart(parts, coerceScalarToText(value, ctx.numeric), delimiter, ignoreEmpty);
}

function validateTextBoundaryFlag(
  value: CellValue,
  ctx: EvalContext,
): number | SpreadsheetError {
  const flag = getLiftedCountArg(value, ctx);
  if (isError(flag)) return flag;
  if (flag !== 0 && flag !== 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return flag;
}

function findDelimiterOccurrences(
  text: string,
  delimiter: string,
  caseInsensitive: boolean,
): number[] {
  const source = caseInsensitive ? text.toLowerCase() : text;
  const target = caseInsensitive ? delimiter.toLowerCase() : delimiter;
  const occurrences: number[] = [];
  let startIndex = 0;

  while (startIndex <= source.length - target.length) {
    const index = source.indexOf(target, startIndex);
    if (index < 0) break;
    occurrences.push(index);
    startIndex = index + Math.max(target.length, 1);
  }

  return occurrences;
}

function resolveTextBoundary(
  text: string,
  delimiter: string,
  instance: number,
  caseInsensitive: boolean,
  matchEnd: boolean,
  ifNotFound: CellValue,
  returnAfterMatch: boolean,
): CellValue {
  if (text === "") return "";
  if (instance === 0) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  if (delimiter === "") {
    if (instance > 0) {
      return returnAfterMatch ? text : "";
    }
    return returnAfterMatch ? "" : text;
  }

  const occurrences = findDelimiterOccurrences(text, delimiter, caseInsensitive);
  if (matchEnd) {
    occurrences.push(text.length);
  }

  if (Math.abs(instance) > occurrences.length) {
    return ifNotFound;
  }

  const matchIndex = instance > 0
    ? occurrences[instance - 1]
    : occurrences[occurrences.length + instance];

  if (returnAfterMatch) {
    if (matchIndex === text.length) return "";
    return text.slice(matchIndex + delimiter.length);
  }
  return text.slice(0, matchIndex);
}

function splitTextTokens(
  text: string,
  delimiter: string,
  ignoreEmpty: boolean,
  caseInsensitive = false,
): string[] {
  const occurrences = findDelimiterOccurrences(text, delimiter, caseInsensitive);
  if (occurrences.length === 0) {
    return ignoreEmpty && text === "" ? [] : [text];
  }

  const parts: string[] = [];
  let lastIndex = 0;
  for (const index of occurrences) {
    parts.push(text.slice(lastIndex, index));
    lastIndex = index + delimiter.length;
  }
  parts.push(text.slice(lastIndex));
  return ignoreEmpty ? parts.filter((part) => part !== "") : parts;
}

function liftTextBoundary(
  text: FormulaResult,
  delimiter: FormulaResult,
  instance: FormulaResult,
  matchMode: FormulaResult,
  matchEnd: FormulaResult,
  ifNotFound: FormulaResult,
  ctx: EvalContext,
  returnAfterMatch: boolean,
): FormulaResult {
  const values = [text, delimiter, instance, matchMode, matchEnd, ifNotFound];
  const shape = resolveArrayLiftShape(values);
  if (isError(shape)) return shape;

  const mapCell = (
    textCell: CellValue,
    delimiterCell: CellValue,
    instanceCell: CellValue,
    matchModeCell: CellValue,
    matchEndCell: CellValue,
    ifNotFoundCell: CellValue,
  ): CellValue => {
    const instanceValue = getLiftedCountArg(instanceCell, ctx);
    if (isError(instanceValue)) return instanceValue;
    const matchModeValue = validateTextBoundaryFlag(matchModeCell, ctx);
    if (isError(matchModeValue)) return matchModeValue;
    const matchEndValue = validateTextBoundaryFlag(matchEndCell, ctx);
    if (isError(matchEndValue)) return matchEndValue;
    return resolveTextBoundary(
      coerceScalarToText(textCell, ctx.numeric),
      coerceScalarToText(delimiterCell, ctx.numeric),
      instanceValue,
      matchModeValue === 1,
      matchEndValue === 1,
      ifNotFoundCell,
      returnAfterMatch,
    );
  };

  if (shape === null) {
    if (values.some(isArrayLikeValue)) return new SpreadsheetError(ErrorType.VALUE);
    if (isError(text)) return text;
    if (isError(delimiter)) return delimiter;
    if (isError(instance)) return instance;
    if (isError(matchMode)) return matchMode;
    if (isError(matchEnd)) return matchEnd;
    return mapCell(text, delimiter, instance, matchMode, matchEnd, ifNotFound);
  }

  return createLiftedArrayValue(shape, (position) => {
    const textCell = getLiftedElement(text, position.rowIndex, position.colIndex);
    if (isError(textCell)) return textCell;
    const delimiterCell = getLiftedElement(delimiter, position.rowIndex, position.colIndex);
    if (isError(delimiterCell)) return delimiterCell;
    const instanceCell = getLiftedElement(instance, position.rowIndex, position.colIndex);
    if (isError(instanceCell)) return instanceCell;
    const matchModeCell = getLiftedElement(matchMode, position.rowIndex, position.colIndex);
    if (isError(matchModeCell)) return matchModeCell;
    const matchEndCell = getLiftedElement(matchEnd, position.rowIndex, position.colIndex);
    if (isError(matchEndCell)) return matchEndCell;
    const ifNotFoundCell = getLiftedElement(ifNotFound, position.rowIndex, position.colIndex);
    return mapCell(
      textCell,
      delimiterCell,
      instanceCell,
      matchModeCell,
      matchEndCell,
      ifNotFoundCell,
    );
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
    id: "unichar",
    canonicalName: "UNICHAR",
    category: "text",
    localizedNames: {
      en: ["UNICHAR"],
      fr: ["UNICHAR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const numeric = coerceScalarToNumeric(cell, ctx.numeric);
        if (isError(numeric)) return numeric.type === ErrorType.VALUE
          ? new SpreadsheetError(ErrorType.NA)
          : numeric;
        const code = Math.trunc(ctx.numeric.toApproxNumber(numeric));
        if (code === 0 || code < 0 || code > 0x10FFFF) {
          return new SpreadsheetError(ErrorType.VALUE);
        }
        if (code >= 0xD800 && code <= 0xDFFF) {
          return new SpreadsheetError(ErrorType.NA);
        }
        return String.fromCodePoint(code);
      });
    },
  },
  {
    id: "unicode",
    canonicalName: "UNICODE",
    category: "text",
    localizedNames: {
      en: ["UNICODE"],
      fr: ["UNICODE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const text = coerceScalarToText(cell, ctx.numeric);
        if (text === "") return new SpreadsheetError(ErrorType.VALUE);
        const firstCodeUnit = text.charCodeAt(0);
        if (firstCodeUnit >= 0xDC00 && firstCodeUnit <= 0xDFFF) {
          return new SpreadsheetError(ErrorType.VALUE);
        }
        if (firstCodeUnit >= 0xD800 && firstCodeUnit <= 0xDBFF) {
          const secondCodeUnit = text.charCodeAt(1);
          if (!(secondCodeUnit >= 0xDC00 && secondCodeUnit <= 0xDFFF)) {
            return new SpreadsheetError(ErrorType.VALUE);
          }
        }
        const codePoint = text.codePointAt(0);
        return codePoint === undefined
          ? new SpreadsheetError(ErrorType.VALUE)
          : ctx.numeric.fromNumber(codePoint);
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
        if (code < 1 || code > 255) return new SpreadsheetError(ErrorType.VALUE);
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
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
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
    id: "textjoin",
    canonicalName: "TEXTJOIN",
    category: "text",
    localizedNames: {
      en: ["TEXTJOIN"],
      fr: ["JOINDRE.TEXTE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3) return new SpreadsheetError(ErrorType.VALUE);
      const delimiter = evaluate(args[0], ctx);
      if (isError(delimiter)) return delimiter;
      const delimiterText = coerceToText(delimiter, ctx.numeric);

      const ignoreEmptyValue = evaluate(args[1], ctx);
      const ignoreEmptyNumeric = coerceToNumeric(ignoreEmptyValue, ctx.numeric);
      if (isError(ignoreEmptyNumeric)) return ignoreEmptyNumeric;
      const ignoreEmpty = !ctx.numeric.isZero(ignoreEmptyNumeric);

      const parts: string[] = [];
      for (let index = 2; index < args.length; index += 1) {
        const value = evaluate(args[index], ctx);
        const joinError = appendTextJoinValue(parts, value, delimiterText, ignoreEmpty, ctx);
        if (joinError) return joinError;
      }

      return parts.join(delimiterText);
    },
  },
  {
    id: "textbefore",
    canonicalName: "TEXTBEFORE",
    category: "text",
    localizedNames: {
      en: ["TEXTBEFORE"],
      fr: ["TEXTEAVANT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 6) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      const delimiter = evaluate(args[1], ctx);
      const instance = args.length >= 3 ? evaluate(args[2], ctx) : ctx.numeric.fromNumber(1);
      const matchMode = args.length >= 4 ? evaluate(args[3], ctx) : ctx.numeric.fromNumber(0);
      const matchEnd = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);
      const ifNotFound = args.length >= 6 ? evaluate(args[5], ctx) : new SpreadsheetError(ErrorType.NA);
      return liftTextBoundary(
        text,
        delimiter,
        instance,
        matchMode,
        matchEnd,
        ifNotFound,
        ctx,
        false,
      );
    },
  },
  {
    id: "textafter",
    canonicalName: "TEXTAFTER",
    category: "text",
    localizedNames: {
      en: ["TEXTAFTER"],
      fr: ["TEXTEAPRES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 6) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      const delimiter = evaluate(args[1], ctx);
      const instance = args.length >= 3 ? evaluate(args[2], ctx) : ctx.numeric.fromNumber(1);
      const matchMode = args.length >= 4 ? evaluate(args[3], ctx) : ctx.numeric.fromNumber(0);
      const matchEnd = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);
      const ifNotFound = args.length >= 6 ? evaluate(args[5], ctx) : new SpreadsheetError(ErrorType.NA);
      return liftTextBoundary(
        text,
        delimiter,
        instance,
        matchMode,
        matchEnd,
        ifNotFound,
        ctx,
        true,
      );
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
        return sliceExcelText(sourceText, 0, count);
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
        const sourceChars = splitExcelChars(sourceText);
        return sourceChars.slice(Math.max(0, sourceChars.length - count)).join("");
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
        return sliceExcelText(sourceText, startIndex - 1, startIndex - 1 + count);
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
        (text) => ctx.numeric.fromNumber(splitExcelChars(text).length),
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
        // Excel TRIM only targets ASCII space (U+0020). It does not remove
        // non-breaking spaces (U+00A0) or other Unicode whitespace characters.
        (text) => text.replace(/^ +| +$/g, "").replace(/ +/g, " "),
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
        (leftCell, rightCell) => {
          // Excel EXACT compares text strings literally. When one argument is a
          // number and the other is a text string (even one that looks like that
          // number), Excel returns FALSE — it does not coerce numbers to text.
          const leftIsText = typeof leftCell === "string";
          const rightIsText = typeof rightCell === "string";
          if (leftIsText !== rightIsText) return false;
          return coerceScalarToText(leftCell, ctx.numeric) === coerceScalarToText(rightCell, ctx.numeric);
        },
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
        const sourceChars = splitExcelChars(sourceText);
        const sourceStartIndex = Math.min(sourceChars.length, startIndex - 1);
        return sourceChars.slice(0, sourceStartIndex).join("") +
          replacementText +
          sourceChars.slice(sourceStartIndex + length).join("");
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
      const startArg = args.length === 3 ? evaluate(args[2], ctx) : ctx.numeric.fromNumber(1);
      return liftTernary(needle, haystack, startArg, (needleCell, haystackCell, startCell) => {
        const startIndex = getLiftedCountArg(startCell, ctx);
        if (isError(startIndex)) return startIndex;
        const position = findTextPositionSearch(
          coerceScalarToText(needleCell, ctx.numeric),
          coerceScalarToText(haystackCell, ctx.numeric),
          startIndex,
        );
        if (isError(position)) return position;
        return ctx.numeric.fromNumber(position);
      });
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
  {
    id: "textsplit",
    canonicalName: "TEXTSPLIT",
    category: "text",
    localizedNames: {
      en: ["TEXTSPLIT"],
      fr: ["TEXTSPLIT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 6) return new SpreadsheetError(ErrorType.VALUE);
      const textValue = evaluate(args[0], ctx);
      if (isError(textValue)) return textValue;
      const colDelimiterValue = evaluate(args[1], ctx);
      if (isError(colDelimiterValue)) return colDelimiterValue;
      const rowDelimiterValue = args.length >= 3 ? evaluate(args[2], ctx) : null;
      if (isError(rowDelimiterValue)) return rowDelimiterValue;
      const text = coerceToText(textValue, ctx.numeric);
      const colDelimiter = coerceToText(colDelimiterValue, ctx.numeric);
      const rowDelimiter = rowDelimiterValue === null ? null : coerceToText(rowDelimiterValue, ctx.numeric);
      const ignoreEmpty = args.length >= 4 && (() => {
        const flag = evaluate(args[3], ctx);
        if (isError(flag)) return flag;
        const numeric = coerceToNumeric(flag, ctx.numeric);
        if (isError(numeric)) return numeric;
        return !ctx.numeric.isZero(numeric);
      })();
      if (isError(ignoreEmpty)) return ignoreEmpty;
      const matchMode = args.length >= 5 && (() => {
        const flag = evaluate(args[4], ctx);
        if (isError(flag)) return flag;
        const numeric = coerceToNumeric(flag, ctx.numeric);
        if (isError(numeric)) return numeric;
        const mode = Math.trunc(ctx.numeric.toApproxNumber(numeric));
        if (mode !== 0 && mode !== 1) {
          return new SpreadsheetError(ErrorType.VALUE);
        }
        return mode;
      })();
      if (isError(matchMode)) return matchMode;
      const padWith = args.length >= 6 ? evaluate(args[5], ctx) : new SpreadsheetError(ErrorType.NA);

      const rowParts = rowDelimiter === null
        ? [text]
        : splitTextTokens(text, rowDelimiter, ignoreEmpty, matchMode === 1);
      const rows = rowParts.map((rowPart) => (
        splitTextTokens(rowPart, colDelimiter, ignoreEmpty, matchMode === 1)
      ));
      const normalizedRows = rows.length > 0 ? rows : [[]];
      const width = normalizedRows.reduce((maxWidth, row) => Math.max(maxWidth, row.length), 0);
      return {
        kind: "array",
        height: normalizedRows.length,
        width,
        values: normalizedRows.map((row) => (
          Array.from({ length: width }, (_value, index) => row[index] ?? padWith)
        )),
      };
    },
  },
  {
    id: "valuetotext",
    canonicalName: "VALUETOTEXT",
    category: "text",
    localizedNames: {
      en: ["VALUETOTEXT"],
      fr: ["VALUETOTEXT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      // Resolve format argument (default 0 = concise)
      let strict = false;
      if (args.length === 2) {
        const formatArg = evaluate(args[1], ctx);
        if (isError(formatArg)) return formatArg;
        const formatScalar = isArrayLikeValue(formatArg)
          ? formatArg.values[0]?.[0] ?? null
          : formatArg;
        if (isError(formatScalar)) return formatScalar;
        const formatNum = getLiftedCountArg(formatScalar, ctx);
        if (isError(formatNum)) return formatNum;
        if (formatNum !== 0 && formatNum !== 1) return new SpreadsheetError(ErrorType.VALUE);
        strict = formatNum === 1;
      }
      return liftUnary(
        value,
        (cell) => scalarToValueTextResult(cell, strict, ctx),
        { propagateErrors: false },
      );
    },
  },
  {
    id: "arraytotext",
    canonicalName: "ARRAYTOTEXT",
    category: "text",
    localizedNames: {
      en: ["ARRAYTOTEXT"],
      fr: ["ARRAYTOTEXT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const arrayArg = evaluate(args[0], ctx);
      if (isError(arrayArg)) return arrayArg;
      // Resolve format argument (default 0 = concise)
      let strict = false;
      if (args.length === 2) {
        const formatArg = evaluate(args[1], ctx);
        if (isError(formatArg)) return formatArg;
        const formatScalar = isArrayLikeValue(formatArg)
          ? formatArg.values[0]?.[0] ?? null
          : formatArg;
        if (isError(formatScalar)) return formatScalar;
        const formatNum = getLiftedCountArg(formatScalar, ctx);
        if (isError(formatNum)) return formatNum;
        if (formatNum !== 0 && formatNum !== 1) return new SpreadsheetError(ErrorType.VALUE);
        strict = formatNum === 1;
      }
      // Resolve 2D values from array/reference or treat scalar as 1x1
      const rows: CellValue[][] = isArrayLikeValue(arrayArg)
        ? arrayArg.values
        : [[arrayArg]];
      if (strict) {
        // Strict mode: rows separated by ";", values within a row separated by ","
        // wrapped in curly braces
        const rowStrings = rows.map((row) =>
          row.map((cell) => scalarToValueText(cell, true, ctx)).join(","),
        );
        return `{${rowStrings.join(";")}}`;
      }
      // Concise mode: all values joined with ", " (row-major, no row separation)
      const parts: string[] = [];
      for (const row of rows) {
        for (const cell of row) {
          parts.push(scalarToValueText(cell, false, ctx));
        }
      }
      return parts.join(", ");
    },
  },
];
