import type { CellValue } from "@msheet/core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "@msheet/formula/function-definition";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import {
  createLiftedArrayValue,
  getLiftedElement,
  liftUnary,
  resolveArrayLiftShape,
} from "@msheet/formula/array-lifting";
import { coerceScalarToNumeric, coerceScalarToText, coerceToNumeric, coerceToText } from "@msheet/formula/coercion";
import type { EvalContext } from "@msheet/formula/eval-context";
import {
  getArrayLikeScalarValue,
  isArrayLikeValue,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import {
  createVectorizedFunctionImplementation,
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "@msheet/formula/function-runner";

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

type TextFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters" | "compiledCall">;

function defineVectorizedTextFunction(
  definition: TextFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: EvalContext,
  ) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction<EvalContext>(definition, implementation, {compiledCall});
}

function defineUnaryTextFunction(
  definition: TextFunctionBase,
  implementation: (text: string, ctx: EvalContext) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedTextFunction(
    {
      ...definition,
      parameters: [{ kind: "scalar", signatureId: "text" }],
    },
    ([value], ctx) => implementation(coerceScalarToText(value as CellValue, ctx.numeric), ctx),
    compiledCall,
  );
}

function defineTextWithCountFunction(
  definition: TextFunctionBase,
  implementation: (text: string, count: number, ctx: EvalContext) => CellValue,
  defaultCount?: number,
): FormulaFunctionDefinition {
  return defineVectorizedTextFunction(
    {
      ...definition,
      parameters: [
        { kind: "scalar", signatureId: "text" },
        defaultCount === undefined
          ? { kind: "count", signatureId: "num_chars" }
          : {
              kind: "count",
              optional: true,
              defaultValue: defaultCount,
              signatureId: "num_chars",
            },
      ],
    },
    ([text, count], ctx) => implementation(
      coerceScalarToText(text as CellValue, ctx.numeric),
      count as number,
      ctx,
    ),
  );
}

function defineTextWithTwoCountsFunction(
  definition: TextFunctionBase,
  implementation: (
    text: string,
    firstCount: number,
    secondCount: number,
    ctx: EvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedTextFunction(
    {
      ...definition,
      parameters: [
        { kind: "scalar", signatureId: "text" },
        { kind: "count", signatureId: "start_num" },
        { kind: "count", signatureId: "num_chars" },
      ],
    },
    ([text, firstCount, secondCount], ctx) => implementation(
      coerceScalarToText(text as CellValue, ctx.numeric),
      firstCount as number,
      secondCount as number,
      ctx,
    ),
  );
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

function findTextSplitDelimiterOccurrences(
  text: string,
  delimiters: readonly string[],
  caseInsensitive: boolean,
): Array<{ index: number; length: number }> {
  if (delimiters.length === 1) {
    const delimiter = delimiters[0] ?? "";
    return findDelimiterOccurrences(text, delimiter, caseInsensitive).map((index) => ({
      index,
      length: delimiter.length,
    }));
  }

  const source = caseInsensitive ? text.toLowerCase() : text;
  const targets = delimiters.map((delimiter) =>
    caseInsensitive ? delimiter.toLowerCase() : delimiter,
  );
  const occurrences: Array<{ index: number; length: number }> = [];
  let startIndex = 0;

  while (startIndex <= source.length) {
    let best: { index: number; length: number } | null = null;
    for (const target of targets) {
      const index = source.indexOf(target, startIndex);
      if (index < 0) continue;
      if (
        best === null ||
        index < best.index ||
        (index === best.index && target.length > best.length)
      ) {
        best = { index, length: target.length };
      }
    }
    if (best === null) break;
    occurrences.push(best);
    startIndex = best.index + Math.max(best.length, 1);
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
  delimiter: string | readonly string[],
  ignoreEmpty: boolean,
  caseInsensitive = false,
): string[] {
  const delimiters = Array.isArray(delimiter) ? delimiter : [delimiter];
  const occurrences = findTextSplitDelimiterOccurrences(text, delimiters, caseInsensitive);
  if (occurrences.length === 0) {
    return ignoreEmpty && text === "" ? [] : [text];
  }

  const parts: string[] = [];
  let lastIndex = 0;
  for (const { index, length } of occurrences) {
    parts.push(text.slice(lastIndex, index));
    lastIndex = index + length;
  }
  parts.push(text.slice(lastIndex));
  return ignoreEmpty ? parts.filter((part) => part !== "") : parts;
}

function getTextSplitDelimiters(
  value: FormulaResult,
  ctx: EvalContext,
): string[] | SpreadsheetError {
  if (!isArrayLikeValue(value)) {
    return [coerceToText(value, ctx.numeric)];
  }

  const delimiters: string[] = [];
  for (const row of value.values) {
    for (const cell of row) {
      if (isError(cell)) return cell;
      delimiters.push(coerceScalarToText(cell, ctx.numeric));
    }
  }
  return delimiters;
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
    return mapCell(
      text as CellValue,
      delimiter as CellValue,
      instance as CellValue,
      matchMode as CellValue,
      matchEnd as CellValue,
      ifNotFound as CellValue,
    );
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
  }, ctx.resources);
}

const substituteAllImplementation = createVectorizedFunctionImplementation({
  parameters: [{ kind: "scalar" }, { kind: "scalar" }, { kind: "scalar" }],
  implementation: ([text, oldText, newText], ctx) => {
    const sourceText = coerceScalarToText(text as CellValue, ctx.numeric);
    const searchText = coerceScalarToText(oldText as CellValue, ctx.numeric);
    const replacementText = coerceScalarToText(newText as CellValue, ctx.numeric);
    if (searchText === "") return sourceText;
    return sourceText.split(searchText).join(replacementText);
  },
});

const substituteOccurrenceImplementation = createVectorizedFunctionImplementation({
  parameters: [
    { kind: "scalar" },
    { kind: "scalar" },
    { kind: "scalar" },
    { kind: "count" },
  ],
  implementation: ([text, oldText, newText, occurrence], ctx) => {
    const sourceText = coerceScalarToText(text as CellValue, ctx.numeric);
    const searchText = coerceScalarToText(oldText as CellValue, ctx.numeric);
    const replacementText = coerceScalarToText(newText as CellValue, ctx.numeric);
    if (searchText === "") return sourceText;
    const occurrenceNumber = occurrence as number;
    if (occurrenceNumber < 1) return new SpreadsheetError(ErrorType.VALUE);
    return replaceNthOccurrence(sourceText, searchText, replacementText, occurrenceNumber);
  },
});

// ---------------------------------------------------------------------------
// REGEX / BAHTTEXT helpers
// ---------------------------------------------------------------------------

/**
 * Resolves the optional `case_sensitivity` argument for the REGEX functions.
 * Excel treats `0` (the default when the argument is omitted) as
 * case-sensitive and any non-zero numeric/boolean value as case-insensitive.
 * Returns `true` when the match should be case-sensitive.
 */
function resolveRegexCaseSensitivity(
  value: FormulaResult,
  ctx: EvalContext,
): boolean | SpreadsheetError {
  if (isArrayLikeValue(value)) {
    const scalar = getArrayLikeScalarValue(value);
    if (isError(scalar)) return scalar;
    return resolveRegexCaseSensitivity(scalar, ctx);
  }
  if (isError(value)) return value;
  if (value === null) return true;
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  // 0 → case-sensitive (true). Non-zero → case-insensitive (false).
  return ctx.numeric.isZero(numeric);
}

function compileRegexPattern(
  pattern: string,
  caseSensitive: boolean,
  global: boolean,
): RegExp | SpreadsheetError {
  try {
    let normalizedPattern = pattern;
    let normalizedCaseSensitive = caseSensitive;
    const inlineFlags = normalizedPattern.match(/^(?:\(\?(-?i)\))+/);
    if (inlineFlags) {
      const directives = inlineFlags[0].match(/\(\?(-?i)\)/g) ?? [];
      for (const directive of directives) {
        normalizedCaseSensitive = directive === "(?-i)";
      }
      normalizedPattern = normalizedPattern.slice(inlineFlags[0].length);
    }

    const flags = `u${global ? "g" : ""}${normalizedCaseSensitive ? "" : "i"}`;
    return new RegExp(normalizedPattern, flags);
  } catch {
    return new SpreadsheetError(ErrorType.VALUE);
  }
}

const THAI_DIGITS = [
  "ศูนย์",
  "หนึ่ง",
  "สอง",
  "สาม",
  "สี่",
  "ห้า",
  "หก",
  "เจ็ด",
  "แปด",
  "เก้า",
] as const;

const THAI_PLACES = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"] as const;

/**
 * Reads a non-negative integer less than 1,000,000 as Thai text.
 * `isLargerChunk` signals that this chunk is the non-units portion of a
 * larger number (i.e. there is a ล้าน chunk after this one); in that case a
 * chunk value of `1` still reads as หนึ่ง (not suppressed). We keep the
 * Thai special-case reads for tens (ยี่/สิบ) and the units-position เอ็ด.
 */
function readThaiSubMillion(value: number, isLargerChunk: boolean): string {
  if (value === 0) return isLargerChunk ? "" : THAI_DIGITS[0];

  const digits: number[] = [];
  let remaining = value;
  while (remaining > 0) {
    digits.push(remaining % 10);
    remaining = Math.floor(remaining / 10);
  }

  let result = "";
  for (let positionIndex = digits.length - 1; positionIndex >= 0; positionIndex -= 1) {
    const digit = digits[positionIndex];
    if (digit === 0) continue;
    const placeWord = THAI_PLACES[positionIndex];
    if (positionIndex === 1) {
      // Tens place: 2→ยี่, 1→(omit digit word), else normal digit word.
      if (digit === 1) {
        result += placeWord;
      } else if (digit === 2) {
        result += "ยี่" + placeWord;
      } else {
        result += THAI_DIGITS[digit] + placeWord;
      }
    } else if (positionIndex === 0) {
      // Units place: if the tens digit is present (>=1), read 1 as เอ็ด.
      if (digit === 1 && digits.length >= 2 && digits[1] !== 0) {
        result += "เอ็ด";
      } else {
        result += THAI_DIGITS[digit];
      }
    } else {
      result += THAI_DIGITS[digit] + placeWord;
    }
  }

  return result;
}

/**
 * Reads a non-negative integer as Thai text using the standard ล้าน chunking
 * (groups of six digits). Returns ศูนย์ for zero.
 */
function readThaiInteger(value: number): string {
  if (value === 0) return THAI_DIGITS[0];
  const chunks: number[] = [];
  let remaining = value;
  while (remaining > 0) {
    chunks.push(remaining % 1_000_000);
    remaining = Math.floor(remaining / 1_000_000);
  }
  let result = "";
  for (let index = chunks.length - 1; index >= 0; index -= 1) {
    const chunkValue = chunks[index];
    // A chunk value of zero contributes nothing (it represents a skipped
    // millions block such as in 1,000,000,000,000).
    if (chunkValue === 0) continue;
    result += readThaiSubMillion(chunkValue, index > 0);
    if (index > 0) result += "ล้าน";
  }
  return result;
}

/**
 * Formats a positive or negative number as Excel's BAHTTEXT Thai currency
 * string. The fractional portion is rounded to two decimals; the sign is
 * rendered as the ลบ prefix.
 */
function formatBahtText(value: number): string {
  const sign = value < 0 ? "ลบ" : "";
  const absolute = Math.abs(value);
  // Round to two decimals in the satang domain to avoid binary-float drift.
  const satangTotal = Math.round(absolute * 100);
  const bahtUnits = Math.floor(satangTotal / 100);
  const satangUnits = satangTotal - bahtUnits * 100;
  const bahtText = readThaiInteger(bahtUnits);
  if (satangUnits === 0) {
    return `${sign}${bahtText}บาทถ้วน`;
  }
  const satangText = readThaiSubMillion(satangUnits, false);
  return `${sign}${bahtText}บาท${satangText}สตางค์`;
}

export const TEXT_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedTextFunction(
    {
      id: "arabic",
      canonicalName: "ARABIC",
      category: "text",
      parameters: [{ kind: "scalar" }],
    },
    ([value], ctx) => {
      if (typeof value !== "string") return new SpreadsheetError(ErrorType.VALUE);
      const decoded = decodeRomanNumber(value);
      if (isError(decoded)) return decoded;
      return ctx.numeric.fromNumber(decoded);
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "unichar",
      canonicalName: "UNICHAR",
      category: "text",
      parameters: [{ kind: "scalar" }],
    },
    ([value], ctx) => {
      const numeric = coerceScalarToNumeric(value as CellValue, ctx.numeric);
      if (isError(numeric)) {
        return numeric.type === ErrorType.VALUE
          ? new SpreadsheetError(ErrorType.NA)
          : numeric;
      }
      const code = Math.trunc(ctx.numeric.toApproxNumber(numeric));
      if (code === 0 || code < 0 || code > 0x10FFFF) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      if (code >= 0xD800 && code <= 0xDFFF) {
        return new SpreadsheetError(ErrorType.NA);
      }
      return String.fromCodePoint(code);
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "unicode",
      canonicalName: "UNICODE",
      category: "text",
      parameters: [{ kind: "scalar" }],
    },
    ([value], ctx) => {
      const text = coerceScalarToText(value as CellValue, ctx.numeric);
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
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "char",
      canonicalName: "CHAR",
      category: "text",
      parameters: [{ kind: "count" }],
    },
    ([value]) => {
      const code = value as number;
      if (code < 1 || code > 255) return new SpreadsheetError(ErrorType.VALUE);
      return String.fromCharCode(code);
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "code",
      canonicalName: "CODE",
      category: "text",
      parameters: [{ kind: "scalar" }],
    },
    ([value], ctx) => {
      const text = coerceScalarToText(value as CellValue, ctx.numeric);
      if (text === "") return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(text.charCodeAt(0));
    },
  ),
  {
    id: "concatenate",
    canonicalName: "CONCATENATE",
    category: "text",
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
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 6) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      const delimiter = evaluate(args[1], ctx);
      const instance = args.length >= 3 && args[2]?.type !== "omitted"
        ? evaluate(args[2], ctx)
        : ctx.numeric.fromNumber(1);
      const matchMode = args.length >= 4 && args[3]?.type !== "omitted"
        ? evaluate(args[3], ctx)
        : ctx.numeric.fromNumber(0);
      const matchEnd = args.length >= 5 && args[4]?.type !== "omitted"
        ? evaluate(args[4], ctx)
        : ctx.numeric.fromNumber(0);
      const ifNotFound = args.length >= 6 && args[5]?.type !== "omitted"
        ? evaluate(args[5], ctx)
        : new SpreadsheetError(ErrorType.NA);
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
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 6) return new SpreadsheetError(ErrorType.VALUE);
      const text = evaluate(args[0], ctx);
      const delimiter = evaluate(args[1], ctx);
      const instance = args.length >= 3 && args[2]?.type !== "omitted"
        ? evaluate(args[2], ctx)
        : ctx.numeric.fromNumber(1);
      const matchMode = args.length >= 4 && args[3]?.type !== "omitted"
        ? evaluate(args[3], ctx)
        : ctx.numeric.fromNumber(0);
      const matchEnd = args.length >= 5 && args[4]?.type !== "omitted"
        ? evaluate(args[4], ctx)
        : ctx.numeric.fromNumber(0);
      const ifNotFound = args.length >= 6 && args[5]?.type !== "omitted"
        ? evaluate(args[5], ctx)
        : new SpreadsheetError(ErrorType.NA);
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
  defineTextWithCountFunction(
    {
      id: "left",
      canonicalName: "LEFT",
      category: "text",
    },
    (sourceText, count) => {
      if (count < 0) return new SpreadsheetError(ErrorType.VALUE);
      return sliceExcelText(sourceText, 0, count);
    },
    1,
  ),
  defineTextWithCountFunction(
    {
      id: "right",
      canonicalName: "RIGHT",
      category: "text",
    },
    (sourceText, count) => {
      if (count < 0) return new SpreadsheetError(ErrorType.VALUE);
      const sourceChars = splitExcelChars(sourceText);
      return sourceChars.slice(Math.max(0, sourceChars.length - count)).join("");
    },
    1,
  ),
  defineTextWithTwoCountsFunction(
    {
      id: "mid",
      canonicalName: "MID",
      category: "text",
    },
    (sourceText, startIndex, count) => {
      if (startIndex < 1 || count < 0) return new SpreadsheetError(ErrorType.VALUE);
      return sliceExcelText(sourceText, startIndex - 1, startIndex - 1 + count);
    },
  ),
  defineUnaryTextFunction(
    {
      id: "len",
      canonicalName: "LEN",
      category: "text",
    },
    (text, ctx) => ctx.numeric.fromNumber(splitExcelChars(text).length),
    true,
  ),
  defineUnaryTextFunction(
    {
      id: "clean",
      canonicalName: "CLEAN",
      category: "text",
    },
    (text) => text.replace(/[\x00-\x1F]/g, ""),
  ),
  defineUnaryTextFunction(
    {
      id: "trim",
      canonicalName: "TRIM",
      category: "text",
    },
    // Excel TRIM only targets ASCII space (U+0020). It does not remove
    // non-breaking spaces (U+00A0) or other Unicode whitespace characters.
    (text) => text.replace(/^ +| +$/g, "").replace(/ +/g, " "),
  ),
  defineVectorizedTextFunction(
    {
      id: "exact",
      canonicalName: "EXACT",
      category: "text",
      parameters: [{ kind: "scalar" }, { kind: "scalar" }],
    },
    ([left, right], ctx) => {
      const leftCell = left as CellValue;
      const rightCell = right as CellValue;
      // Excel EXACT compares text strings literally. When one argument is a
      // number and the other is a text string (even one that looks like that
      // number), Excel returns FALSE — it does not coerce numbers to text.
      const leftIsText = typeof leftCell === "string";
      const rightIsText = typeof rightCell === "string";
      if (leftIsText !== rightIsText) return false;
      return coerceScalarToText(leftCell, ctx.numeric) === coerceScalarToText(rightCell, ctx.numeric);
    },
  ),
  {
    id: "substitute",
    canonicalName: "SUBSTITUTE",
    category: "text",
    impl: (args, ctx, evaluate) => {
      if (args.length === 3) return substituteAllImplementation(args, ctx, evaluate);
      if (args.length === 4) return substituteOccurrenceImplementation(args, ctx, evaluate);
      return new SpreadsheetError(ErrorType.VALUE);
    },
  },
  defineVectorizedTextFunction(
    {
      id: "replace",
      canonicalName: "REPLACE",
      category: "text",
      parameters: [
        { kind: "scalar" },
        { kind: "count" },
        { kind: "count" },
        { kind: "scalar" },
      ],
    },
    ([text, start, len, newText], ctx) => {
      const startIndex = start as number;
      const length = len as number;
      if (startIndex < 1 || length < 0) return new SpreadsheetError(ErrorType.VALUE);
      const sourceText = coerceScalarToText(text as CellValue, ctx.numeric);
      const replacementText = coerceScalarToText(newText as CellValue, ctx.numeric);
      const sourceChars = splitExcelChars(sourceText);
      const sourceStartIndex = Math.min(sourceChars.length, startIndex - 1);
      return sourceChars.slice(0, sourceStartIndex).join("") +
        replacementText +
        sourceChars.slice(sourceStartIndex + length).join("");
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "find",
      canonicalName: "FIND",
      category: "text",
      parameters: [
        { kind: "scalar" },
        { kind: "scalar" },
        { kind: "count", optional: true, defaultValue: 1 },
      ],
    },
    ([needle, haystack, startIndex], ctx) => {
      const position = findTextPosition(
        coerceScalarToText(needle as CellValue, ctx.numeric),
        coerceScalarToText(haystack as CellValue, ctx.numeric),
        startIndex as number,
        true,
      );
      if (isError(position)) return position;
      return ctx.numeric.fromNumber(position);
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "search",
      canonicalName: "SEARCH",
      category: "text",
      parameters: [
        { kind: "scalar" },
        { kind: "scalar" },
        { kind: "count", optional: true, defaultValue: 1 },
      ],
    },
    ([needle, haystack, startIndex], ctx) => {
      const position = findTextPositionSearch(
        coerceScalarToText(needle as CellValue, ctx.numeric),
        coerceScalarToText(haystack as CellValue, ctx.numeric),
        startIndex as number,
      );
      if (isError(position)) return position;
      return ctx.numeric.fromNumber(position);
    },
  ),
  defineUnaryTextFunction(
    {
      id: "proper",
      canonicalName: "PROPER",
      category: "text",
    },
    (text) => toProperCase(text),
  ),
  defineVectorizedTextFunction(
    {
      id: "rept",
      canonicalName: "REPT",
      category: "text",
      parameters: [{ kind: "scalar" }, { kind: "count" }],
    },
    ([value, repeatCount], ctx) => {
      const text = coerceScalarToText(value as CellValue, ctx.numeric);
      const count = repeatCount as number;
      if (count < 0) return new SpreadsheetError(ErrorType.VALUE);
      if (text.length * count > MAX_CONCAT_RESULT_LENGTH) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      return text.repeat(count);
    },
  ),
  defineUnaryTextFunction(
    {
      id: "upper",
      canonicalName: "UPPER",
      category: "text",
    },
    (text) => text.toUpperCase(),
  ),
  defineUnaryTextFunction(
    {
      id: "lower",
      canonicalName: "LOWER",
      category: "text",
    },
    (text) => text.toLowerCase(),
  ),
  defineVectorizedTextFunction(
    {
      id: "roman",
      canonicalName: "ROMAN",
      category: "text",
      parameters: [
        { kind: "count" },
        { kind: "scalar", optional: true, defaultValue: 0 },
      ],
    },
    ([number, form], ctx) => {
      const numericValue = number as number;
      const formValue = getLiftedRomanFormArg(form as CellValue, ctx);
      if (isError(formValue)) return formValue;
      if (numericValue < 0 || numericValue > 3999) return new SpreadsheetError(ErrorType.VALUE);
      return encodeRomanNumber(numericValue, formValue);
    },
  ),
  defineVectorizedTextFunction(
    {
      id: "t",
      canonicalName: "T",
      category: "text",
      parameters: [{ kind: "scalar" }],
    },
    ([value]) => typeof value === "string" ? value : "",
  ),
  {
    id: "textsplit",
    canonicalName: "TEXTSPLIT",
    category: "text",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 6) return new SpreadsheetError(ErrorType.VALUE);
      const textValue = evaluate(args[0], ctx);
      if (isError(textValue)) return textValue;
      const colDelimiterValue = evaluate(args[1], ctx);
      if (isError(colDelimiterValue)) return colDelimiterValue;
      const rowDelimiterValue = args.length >= 3 && args[2]?.type !== "omitted"
        ? evaluate(args[2], ctx)
        : null;
      if (isError(rowDelimiterValue)) return rowDelimiterValue;
      const text = coerceToText(textValue, ctx.numeric);
      const colDelimiter = getTextSplitDelimiters(colDelimiterValue, ctx);
      if (isError(colDelimiter)) return colDelimiter;
      const rowDelimiter = rowDelimiterValue === null ? null : getTextSplitDelimiters(rowDelimiterValue, ctx);
      if (isError(rowDelimiter)) return rowDelimiter;
      const ignoreEmpty = args.length >= 4 && args[3]?.type !== "omitted" && (() => {
        const flag = evaluate(args[3], ctx);
        if (isError(flag)) return flag;
        const numeric = coerceToNumeric(flag, ctx.numeric);
        if (isError(numeric)) return numeric;
        return !ctx.numeric.isZero(numeric);
      })();
      if (isError(ignoreEmpty)) return ignoreEmpty;
      const matchMode = args.length >= 5 && args[4]?.type !== "omitted" && (() => {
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
      const padWith = args.length >= 6 && args[5]?.type !== "omitted"
        ? evaluate(args[5], ctx)
        : new SpreadsheetError(ErrorType.NA);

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
        { propagateErrors: false, resources: ctx.resources },
      );
    },
  },
  {
    id: "arraytotext",
    canonicalName: "ARRAYTOTEXT",
    category: "text",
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
  {
    id: "regexextract",
    canonicalName: "REGEXEXTRACT",
    category: "text",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 4) return new SpreadsheetError(ErrorType.VALUE);
      const textValue = evaluate(args[0], ctx);
      const patternValue = evaluate(args[1], ctx);
      if (isError(patternValue)) return patternValue;
      const returnModeRaw = args.length >= 3 && args[2]?.type !== "omitted"
        ? evaluate(args[2], ctx)
        : ctx.numeric.fromNumber(0);
      if (isError(returnModeRaw)) return returnModeRaw;
      const caseArg = args.length >= 4 && args[3]?.type !== "omitted"
        ? evaluate(args[3], ctx)
        : ctx.numeric.fromNumber(0);
      if (isError(caseArg)) return caseArg;

      const patternScalar = isArrayLikeValue(patternValue)
        ? getArrayLikeScalarValue(patternValue)
        : patternValue;
      if (isError(patternScalar)) return patternScalar;
      const patternText = coerceScalarToText(patternScalar, ctx.numeric);

      const returnModeScalar = isArrayLikeValue(returnModeRaw)
        ? getArrayLikeScalarValue(returnModeRaw)
        : returnModeRaw;
      if (isError(returnModeScalar)) return returnModeScalar;
      const returnMode = getLiftedCountArg(returnModeScalar, ctx);
      if (isError(returnMode)) return returnMode;
      if (returnMode !== 0 && returnMode !== 1 && returnMode !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const caseSensitive = resolveRegexCaseSensitivity(caseArg, ctx);
      if (isError(caseSensitive)) return caseSensitive;

      const extractFromCell = (cellText: string): FormulaResult => {
        const regex = compileRegexPattern(
          patternText,
          caseSensitive,
          returnMode === 1,
        );
        if (isError(regex)) return regex;

        if (returnMode === 0) {
          const match = regex.exec(cellText);
          if (!match) return new SpreadsheetError(ErrorType.NA);
          return match[0];
        }

        if (returnMode === 2) {
          const match = regex.exec(cellText);
          if (!match) return new SpreadsheetError(ErrorType.NA);
          // Excel documents a 1-D horizontal spill of the capture groups.
          // When the pattern has no capture groups we fall back to the
          // whole match so that the result never collapses to nothing.
          const groups = match.length > 1
            ? match.slice(1).map((group) => (group ?? ""))
            : [match[0]];
          return {
            kind: "array",
            height: 1,
            width: groups.length,
            values: [groups],
          };
        }

        // returnMode === 1: all matches as a vertical 1-D array.
        const matches: string[] = [];
        for (const match of cellText.matchAll(regex)) {
          matches.push(match[0]);
        }
        if (matches.length === 0) return new SpreadsheetError(ErrorType.NA);
        return {
          kind: "array",
          height: matches.length,
          width: 1,
          values: matches.map((entry) => [entry]),
        };
      };

      // Array-lift over the text argument only when return_mode=0 produces a
      // per-cell scalar. The array-returning modes require a scalar text
      // input because nesting arrays inside arrays is undefined for spills.
      if (returnMode === 0) {
        return liftUnary(
          textValue,
          (cell) => {
            const result = extractFromCell(coerceScalarToText(cell, ctx.numeric));
            // For scalar lift path we can only place scalar cells back in
            // the array; REGEXEXTRACT in mode 0 always returns a scalar.
            return isArrayLikeValue(result)
              ? new SpreadsheetError(ErrorType.VALUE)
              : (result as CellValue);
          },
          { resources: ctx.resources },
        );
      }

      if (isArrayLikeValue(textValue)) {
        const scalar = getArrayLikeScalarValue(textValue);
        if (isError(scalar)) return scalar;
        return extractFromCell(coerceScalarToText(scalar, ctx.numeric));
      }
      if (isError(textValue)) return textValue;
      return extractFromCell(coerceScalarToText(textValue as CellValue, ctx.numeric));
    },
  },
  {
    id: "regexreplace",
    canonicalName: "REGEXREPLACE",
    category: "text",
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 5) return new SpreadsheetError(ErrorType.VALUE);
      const textValue = evaluate(args[0], ctx);
      const patternValue = evaluate(args[1], ctx);
      if (isError(patternValue)) return patternValue;
      const replacementValue = evaluate(args[2], ctx);
      if (isError(replacementValue)) return replacementValue;
      const occurrenceRaw = args.length >= 4 && args[3]?.type !== "omitted"
        ? evaluate(args[3], ctx)
        : ctx.numeric.fromNumber(0);
      if (isError(occurrenceRaw)) return occurrenceRaw;
      const caseArg = args.length >= 5 && args[4]?.type !== "omitted"
        ? evaluate(args[4], ctx)
        : ctx.numeric.fromNumber(0);
      if (isError(caseArg)) return caseArg;

      const patternScalar = isArrayLikeValue(patternValue)
        ? getArrayLikeScalarValue(patternValue)
        : patternValue;
      if (isError(patternScalar)) return patternScalar;
      const patternText = coerceScalarToText(patternScalar, ctx.numeric);

      const replacementScalar = isArrayLikeValue(replacementValue)
        ? getArrayLikeScalarValue(replacementValue)
        : replacementValue;
      if (isError(replacementScalar)) return replacementScalar;
      const replacementText = coerceScalarToText(replacementScalar, ctx.numeric);

      const occurrenceScalar = isArrayLikeValue(occurrenceRaw)
        ? getArrayLikeScalarValue(occurrenceRaw)
        : occurrenceRaw;
      if (isError(occurrenceScalar)) return occurrenceScalar;
      const occurrence = getLiftedCountArg(occurrenceScalar, ctx);
      if (isError(occurrence)) return occurrence;

      const caseSensitive = resolveRegexCaseSensitivity(caseArg, ctx);
      if (isError(caseSensitive)) return caseSensitive;

      const replaceForCell = (cellText: string): CellValue => {
        const regex = compileRegexPattern(patternText, caseSensitive, true);
        if (isError(regex)) return regex;
        if (occurrence === 0) {
          return cellText.replace(regex, replacementText);
        }
        const matches = Array.from(cellText.matchAll(regex));
        if (matches.length === 0) return cellText;

        const targetIndex = occurrence > 0
          ? occurrence - 1
          : matches.length + occurrence;
        if (targetIndex < 0 || targetIndex >= matches.length) {
          return cellText;
        }

        const target = matches[targetIndex];
        const matchText = target[0] ?? "";
        const start = target.index ?? -1;
        if (start < 0) return cellText;

        const placeholderRegex = compileRegexPattern(
          patternText,
          caseSensitive,
          false,
        );
        if (isError(placeholderRegex)) return matchText;
        const expandedReplacement = matchText.replace(
          placeholderRegex,
          replacementText,
        );

        return cellText.slice(0, start)
          + expandedReplacement
          + cellText.slice(start + matchText.length);
      };

      return liftUnary(textValue, (cell) => (
        replaceForCell(coerceScalarToText(cell, ctx.numeric))
      ), { resources: ctx.resources });
    },
  },
  {
    id: "regextest",
    canonicalName: "REGEXTEST",
    category: "text",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
      const textValue = evaluate(args[0], ctx);
      const patternValue = evaluate(args[1], ctx);
      if (isError(patternValue)) return patternValue;
      const caseArg = args.length >= 3
        ? evaluate(args[2], ctx)
        : ctx.numeric.fromNumber(0);
      if (isError(caseArg)) return caseArg;

      const patternScalar = isArrayLikeValue(patternValue)
        ? getArrayLikeScalarValue(patternValue)
        : patternValue;
      if (isError(patternScalar)) return patternScalar;
      const patternText = coerceScalarToText(patternScalar, ctx.numeric);

      const caseSensitive = resolveRegexCaseSensitivity(caseArg, ctx);
      if (isError(caseSensitive)) return caseSensitive;

      const regex = compileRegexPattern(patternText, caseSensitive, false);
      if (isError(regex)) return regex;

      return liftUnary(textValue, (cell) => (
        regex.test(coerceScalarToText(cell, ctx.numeric))
      ), { resources: ctx.resources });
    },
  },
  {
    id: "regexmatch",
    canonicalName: "REGEXMATCH",
    category: "text",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const textValue = evaluate(args[0], ctx);
      const patternValue = evaluate(args[1], ctx);
      if (isError(patternValue)) return patternValue;

      const patternScalar = isArrayLikeValue(patternValue)
        ? getArrayLikeScalarValue(patternValue)
        : patternValue;
      if (isError(patternScalar)) return patternScalar;
      const patternText = coerceScalarToText(patternScalar, ctx.numeric);

      const regex = compileRegexPattern(patternText, true, false);
      if (isError(regex)) return regex;

      return liftUnary(textValue, (cell) => (
        regex.test(coerceScalarToText(cell, ctx.numeric))
      ), { resources: ctx.resources });
    },
  },
  defineVectorizedTextFunction(
    {
      id: "bahttext",
      canonicalName: "BAHTTEXT",
      category: "text",
      parameters: [{ kind: "scalar" }],
    },
    ([value], ctx) => {
      // Excel BAHTTEXT rejects non-numeric text with #VALUE!; coerce only
      // the values that the shared numeric coercion already accepts.
      const numeric = coerceScalarToNumeric(value as CellValue, ctx.numeric);
      if (isError(numeric)) return numeric;
      const approx = ctx.numeric.toApproxNumber(numeric);
      if (!Number.isFinite(approx)) return new SpreadsheetError(ErrorType.VALUE);
      return formatBahtText(approx);
    },
  ),
];
