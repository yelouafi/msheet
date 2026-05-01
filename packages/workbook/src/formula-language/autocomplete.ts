import type { NamedRange } from "@msheet/core/types";
import { coordToLabel } from "@msheet/core/cell-address";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import { resolveFormulaLocale } from "@msheet/formula/formula-locale";
import {
  formatLocalizedFunctionSignatureParameterList,
  getLocalizedFunctionSignature,
} from "../formula/function-signatures";
import { getFunctionLocaleEntry } from "../formula/function-locale-registry";
import type { FormulaFunctionResolutionOptions } from "../formula/function-registry";
import {
  getFunctionDefinitions,
  getFunctionSearchNames,
  getLocalizedFunctionName,
} from "../formula/functions";
import { getFormulaInputParts } from "../formula/input";

const IDENTIFIER_RE = /^[\p{L}_][\p{L}\p{N}_.]*$/u;
const TOKEN_CHAR_RE = /[\p{L}\p{N}_.]/u;
const A1_CELL_REF_RE = /^\$?[A-Z]+\$?\d+$/i;
const DEFAULT_SUGGESTION_LIMIT = 8;

export interface FormulaAutocompleteSuggestion {
  key: string;
  kind: "function" | "name";
  label: string;
  detail: string;
}

export interface FormulaAutocompleteResult {
  query: string;
  replaceStart: number;
  replaceEnd: number;
  suggestions: FormulaAutocompleteSuggestion[];
}

export interface FormulaAutocompleteOptions {
  locale?: string;
  functionLanguage?: string;
  decimalSeparator?: string;
  namedRanges?: Record<string, NamedRange>;
  sheetNames?: Record<string, string>;
  limit?: number;
}

interface SuggestionCandidate {
  key: string;
  kind: "function" | "name";
  label: string;
  detail: string;
  preferredSearchKeys: string[];
  fallbackSearchKeys: string[];
  labelSearchPriority: 0 | 1;
}

export interface AppliedFormulaAutocompleteSuggestion {
  value: string;
  cursor: number;
}

function normalizeSearchKey(value: string): string {
  return value.trim().toUpperCase();
}

function formatNamedRangeDetail(
  namedRange: NamedRange,
  sheetNames: Record<string, string> = {},
): string {
  const start = coordToLabel(namedRange.start);
  const end = coordToLabel(namedRange.end);
  const label = start === end ? start : `${start}:${end}`;
  const sheetName = sheetNames[namedRange.sheetId];
  return sheetName ? `${sheetName}!${label}` : label;
}

function buildFunctionCandidates(
  locale?: string,
  functionLanguage?: string,
  decimalSeparator?: string,
  functionRegistry?: FormulaFunctionResolutionOptions["functionRegistry"],
): SuggestionCandidate[] {
  const formulaLocale = resolveFormulaLocale({ locale, functionLanguage });
  const argumentSeparator = resolveFormulaDialect({
    locale,
    decimalSeparator,
  }).argumentSeparator;
  const resolutionOptions = { functionRegistry };

  return getFunctionDefinitions(resolutionOptions).map((definition) => {
    const localeEntry = getFunctionLocaleEntry(definition.id, formulaLocale, resolutionOptions);
    const localizedLabel = getLocalizedFunctionName(definition.id, formulaLocale, resolutionOptions);
    const label = localizedLabel ?? definition.canonicalName;
    const signature = getLocalizedFunctionSignature(
      definition.id,
      formulaLocale,
      undefined,
      resolutionOptions,
    );
    const preferredSearchKeys = Array.from(new Set(
      (formulaLocale === "en"
        ? [
            definition.canonicalName,
            ...(localeEntry?.displayName ? [localeEntry.displayName] : []),
            ...(localeEntry?.parseNames ?? []),
          ]
        : localeEntry
          ? [
              ...(localeEntry.displayName ? [localeEntry.displayName] : []),
              ...(localeEntry.parseNames ?? []),
            ]
          : []
      )
        .map(normalizeSearchKey)
        .filter(Boolean),
    ));
    const fallbackSearchKeys = Array.from(new Set([
      definition.canonicalName,
      ...getFunctionSearchNames(definition.id, resolutionOptions),
    ]))
      .map(normalizeSearchKey)
      .filter((key) => key && !preferredSearchKeys.includes(key));

    return {
      key: `function:${definition.id}`,
      kind: "function",
      label,
      detail: signature
        ? formatLocalizedFunctionSignatureParameterList(signature, argumentSeparator)
        : "",
      preferredSearchKeys,
      fallbackSearchKeys,
      labelSearchPriority: preferredSearchKeys.includes(normalizeSearchKey(label)) ? 0 : 1,
    };
  });
}

function buildNamedRangeCandidates(
  namedRanges: Record<string, NamedRange>,
  sheetNames: Record<string, string> = {},
): SuggestionCandidate[] {
  return Object.values(namedRanges).map((namedRange) => ({
    key: `name:${normalizeSearchKey(namedRange.name)}`,
    kind: "name",
    label: namedRange.name,
    detail: formatNamedRangeDetail(namedRange, sheetNames),
    preferredSearchKeys: [normalizeSearchKey(namedRange.name)],
    fallbackSearchKeys: [],
    labelSearchPriority: 0,
  }));
}

function getCandidateRank(
  query: string,
  candidate: SuggestionCandidate,
): number | null {
  const normalizedQuery = normalizeSearchKey(query);
  const normalizedLabel = normalizeSearchKey(candidate.label);

  if (normalizedLabel === normalizedQuery) {
    return candidate.labelSearchPriority === 0 ? 0 : 1;
  }
  if (candidate.preferredSearchKeys.includes(normalizedQuery)) return 2;
  if (candidate.fallbackSearchKeys.includes(normalizedQuery)) return 3;
  if (normalizedLabel.startsWith(normalizedQuery)) {
    return candidate.labelSearchPriority === 0 ? 4 : 5;
  }
  if (candidate.preferredSearchKeys.some((key) => key.startsWith(normalizedQuery))) return 6;
  if (candidate.fallbackSearchKeys.some((key) => key.startsWith(normalizedQuery))) return 7;
  return null;
}

function getTokenBounds(
  expression: string,
  cursor: number,
): { start: number; end: number } {
  let start = cursor;
  let end = cursor;

  while (start > 0 && TOKEN_CHAR_RE.test(expression[start - 1]!)) {
    start -= 1;
  }
  while (end < expression.length && TOKEN_CHAR_RE.test(expression[end]!)) {
    end += 1;
  }

  return { start, end };
}

export function getFormulaAutocomplete(
  input: string,
  cursor: number,
  options: FormulaAutocompleteOptions & FormulaFunctionResolutionOptions = {},
): FormulaAutocompleteResult | null {
  const parts = getFormulaInputParts(input);
  if (!parts) return null;
  if (cursor < parts.prefixIndex + 1 || cursor > input.length) return null;

  const expressionCursor = cursor - (parts.prefixIndex + 1);
  const expression = parts.expression;
  const bounds = getTokenBounds(expression, expressionCursor);
  if (bounds.start === bounds.end) return null;

  const query = expression.slice(bounds.start, bounds.end);
  if (!IDENTIFIER_RE.test(query) || A1_CELL_REF_RE.test(query)) return null;

  const precedingChar = bounds.start > 0 ? expression[bounds.start - 1] : "";
  const followingChar = bounds.end < expression.length ? expression[bounds.end] : "";
  if (precedingChar === "!" || followingChar === "!") return null;

  const limit = options.limit ?? DEFAULT_SUGGESTION_LIMIT;
  const candidates = [
    ...buildFunctionCandidates(
      options.locale,
      options.functionLanguage,
      options.decimalSeparator,
      options.functionRegistry,
    ),
    ...buildNamedRangeCandidates(options.namedRanges ?? {}, options.sheetNames),
  ];

  const ranked = candidates
    .map((candidate) => ({
      candidate,
      rank: getCandidateRank(query, candidate),
    }))
    .filter((entry): entry is { candidate: SuggestionCandidate; rank: number } => entry.rank !== null)
    .sort((left, right) =>
      left.rank - right.rank
      || (left.candidate.kind === right.candidate.kind ? 0 : left.candidate.kind === "function" ? -1 : 1)
      || left.candidate.label.length - right.candidate.label.length
      || left.candidate.label.localeCompare(right.candidate.label)
    )
    .slice(0, limit)
    .map(({ candidate }) => ({
      key: candidate.key,
      kind: candidate.kind,
      label: candidate.label,
      detail: candidate.detail,
    }));

  if (ranked.length === 0) return null;

  return {
    query,
    replaceStart: parts.prefixIndex + 1 + bounds.start,
    replaceEnd: parts.prefixIndex + 1 + bounds.end,
    suggestions: ranked,
  };
}

export function applyFormulaAutocompleteSuggestion(
  input: string,
  suggestion: FormulaAutocompleteSuggestion,
  result: FormulaAutocompleteResult,
): AppliedFormulaAutocompleteSuggestion {
  const before = input.slice(0, result.replaceStart);
  const after = input.slice(result.replaceEnd);
  const shouldAppendOpenParen = suggestion.kind === "function" && !after.startsWith("(");
  const inserted = shouldAppendOpenParen ? `${suggestion.label}(` : suggestion.label;
  const value = `${before}${inserted}${after}`;

  return {
    value,
    cursor: before.length + inserted.length,
  };
}
