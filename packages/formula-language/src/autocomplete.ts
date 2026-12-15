import {
  isCoordInBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { coordToLabel } from "@msheet/core/cell-address";
import {
  getSpreadsheetTableBounds,
  normalizeSpreadsheetTableNameKey,
} from "@msheet/core/tables";
import type { CellCoord, NamedRange, SpreadsheetTable } from "@msheet/core/types";
import { getVisibleNamedRanges } from "@msheet/core/named-ranges";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import { resolveFormulaLocale } from "@msheet/formula/formula-locale";
import { tokenize } from "@msheet/formula/tokenizer";
import {
  formatLocalizedFunctionSignatureParameterList,
  getLocalizedFunctionSignature,
} from "./function-signatures";
import { getFunctionLocaleEntry } from "./function-locale-registry";
import type { FormulaFunctionResolutionOptions } from "./function-registry";
import {
  getFunctionDefinitions,
  getFunctionSearchNames,
  getLocalizedFunctionName,
} from "./functions";
import { getFormulaInputParts } from "./input";

const IDENTIFIER_RE = /^[\p{L}_][\p{L}\p{N}_.]*$/u;
const TOKEN_CHAR_RE = /[\p{L}\p{N}_.]/u;
const A1_CELL_REF_RE = /^\$?[A-Z]+\$?\d+$/i;
const DEFAULT_SUGGESTION_LIMIT = 8;

export interface FormulaAutocompleteSuggestion {
  key: string;
  kind: "function" | "name" | "table" | "tableColumn" | "structuredReference";
  label: string;
  detail: string;
  insertText?: string;
  continueAutocomplete?: boolean;
}

const SUGGESTION_KIND_PRIORITY: Record<FormulaAutocompleteSuggestion["kind"], number> = {
  tableColumn: 0,
  structuredReference: 0,
  name: 1,
  table: 1,
  function: 2,
};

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
  tables?: Record<string, SpreadsheetTable>;
  currentSheetId?: string | null;
  currentCell?: CellCoord | null;
  limit?: number;
}

interface SuggestionCandidate {
  key: string;
  kind: FormulaAutocompleteSuggestion["kind"];
  label: string;
  detail: string;
  insertText?: string;
  continueAutocomplete?: boolean;
  preferredSearchKeys: string[];
  fallbackSearchKeys: string[];
  labelSearchPriority: 0 | 1;
  sortPriority?: number;
}

export interface AppliedFormulaAutocompleteSuggestion {
  value: string;
  cursor: number;
}

interface StructuredReferenceAutocompleteContext {
  query: string;
  replaceStart: number;
  replaceEnd: number;
  table: SpreadsheetTable;
  mode: "implicitCurrentRow" | "explicitCurrentRow" | "tableColumn";
}

const STRUCTURED_REFERENCE_AREA_SUGGESTIONS = [
  { key: "all", label: "#All", insertText: "#All", searchKeys: ["#ALL", "ALL"] },
  { key: "data", label: "#Data", insertText: "#Data", searchKeys: ["#DATA", "DATA"] },
  { key: "headers", label: "#Headers", insertText: "#Headers", searchKeys: ["#HEADERS", "HEADERS"] },
  { key: "totals", label: "#Totals", insertText: "#Totals", searchKeys: ["#TOTALS", "TOTALS"] },
] as const;

function normalizeSearchKey(value: string): string {
  return value.trim().toUpperCase();
}

function formatNamedRangeDetail(
  namedRange: NamedRange,
  sheetNames: Record<string, string> = {},
): string {
  if (namedRange.referenceError) return namedRange.referenceError;
  if (namedRange.refersTo) return namedRange.refersTo;
  const start = coordToLabel(namedRange.start);
  const end = coordToLabel(namedRange.end);
  const label = start === end ? start : `${start}:${end}`;
  const sheetName = sheetNames[namedRange.sheetId];
  return sheetName ? `${sheetName}!${label}` : label;
}

function formatBoundsDetail(
  bounds: RectBounds,
  sheetId: string,
  sheetNames: Record<string, string> = {},
): string {
  const start = coordToLabel(bounds.topLeft);
  const end = coordToLabel(bounds.bottomRight);
  const label = start === end ? start : `${start}:${end}`;
  const sheetName = sheetNames[sheetId];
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
  currentSheetId?: string | null,
): SuggestionCandidate[] {
  return getVisibleNamedRanges(namedRanges, currentSheetId).map((namedRange) => ({
    key: `name:${normalizeSearchKey(namedRange.name)}`,
    kind: "name",
    label: namedRange.name,
    detail: formatNamedRangeDetail(namedRange, sheetNames),
    preferredSearchKeys: [normalizeSearchKey(namedRange.name)],
    fallbackSearchKeys: [],
    labelSearchPriority: 0,
  }));
}

function buildTableNameCandidates(
  tables: Record<string, SpreadsheetTable>,
  sheetNames: Record<string, string> = {},
): SuggestionCandidate[] {
  return Object.values(tables)
    .filter((table) => IDENTIFIER_RE.test(table.name.trim()))
    .map((table) => ({
      key: `table:${normalizeSearchKey(table.name)}`,
      kind: "table",
      label: table.name,
      detail: formatBoundsDetail(getSpreadsheetTableBounds(table), table.sheetId, sheetNames),
      preferredSearchKeys: [normalizeSearchKey(table.name)],
      fallbackSearchKeys: [],
      labelSearchPriority: 0,
    }));
}

function isStructuredReferenceSpecifier(value: string): boolean {
  const specifier = value.trim().replace(/\s+/g, "").toUpperCase();
  return (
    specifier === "#ALL"
    || specifier === "#DATA"
    || specifier === "#HEADERS"
    || specifier === "#TOTALS"
    || specifier === "#THISROW"
  );
}

function getStructuredReferenceColumnName(columnName: string): string | null {
  const trimmed = columnName.trim();
  if (
    trimmed === ""
    || trimmed.includes("[")
    || trimmed.includes("]")
    || trimmed.startsWith("@")
    || isStructuredReferenceSpecifier(trimmed)
  ) {
    return null;
  }

  return trimmed;
}

function canUseSimpleCurrentRowReference(columnName: string): boolean {
  return IDENTIFIER_RE.test(columnName);
}

function formatCurrentRowColumnReference(columnName: string): string | null {
  const structuredColumnName = getStructuredReferenceColumnName(columnName);
  if (!structuredColumnName) return null;

  return canUseSimpleCurrentRowReference(structuredColumnName)
    ? `[@${structuredColumnName}]`
    : `[@[${structuredColumnName}]]`;
}

function formatTableColumnReference(
  table: SpreadsheetTable,
  columnName: string,
): string | null {
  const structuredColumnName = getStructuredReferenceColumnName(columnName);
  if (!structuredColumnName || !IDENTIFIER_RE.test(table.name.trim())) return null;
  return `${table.name}[${structuredColumnName}]`;
}

function formatExplicitCurrentRowColumnReference(
  table: SpreadsheetTable,
  columnName: string,
): string | null {
  if (!IDENTIFIER_RE.test(table.name.trim())) return null;

  const currentRowReference = formatCurrentRowColumnReference(columnName);
  return currentRowReference ? `${table.name}${currentRowReference}` : null;
}

function findCurrentTable(
  tables: Record<string, SpreadsheetTable> | undefined,
  currentSheetId: string | null | undefined,
  currentCell: CellCoord | null | undefined,
): SpreadsheetTable | null {
  if (!tables || !currentSheetId || !currentCell) return null;

  return Object.values(tables).find((table) =>
    table.sheetId === currentSheetId
    && isCoordInBounds(getSpreadsheetTableBounds(table), currentCell)
  ) ?? null;
}

function findTableByName(
  tables: Record<string, SpreadsheetTable> | undefined,
  name: string,
): SpreadsheetTable | null {
  const key = normalizeSpreadsheetTableNameKey(name);
  return Object.values(tables ?? {}).find((table) =>
    normalizeSpreadsheetTableNameKey(table.name) === key
  ) ?? null;
}

function getReplaceEndForStructuredReference(
  expression: string,
  cursor: number,
): number {
  let end = cursor;
  while (end < expression.length && expression[end] !== "]") {
    end += 1;
  }
  while (end < expression.length && expression[end] === "]") {
    end += 1;
  }
  return end;
}

function getCurrentRowStructuredReferenceQuery(partial: string): string | null {
  if (!partial.startsWith("@")) return null;

  const rest = partial.slice(1);
  const query = rest.startsWith("[") ? rest.slice(1) : rest;
  if (query.includes("[") || query.includes("]")) return null;
  return query;
}

function getStructuredReferenceAutocompleteContext(
  expression: string,
  expressionCursor: number,
  options: FormulaAutocompleteOptions,
): StructuredReferenceAutocompleteContext | null {
  const beforeCursor = expression.slice(0, expressionCursor);
  const bracketIndex = beforeCursor.lastIndexOf("[");
  if (bracketIndex < 0 || beforeCursor.slice(bracketIndex).includes("]")) return null;

  const partial = beforeCursor.slice(bracketIndex + 1);
  let tableStart = bracketIndex;
  while (tableStart > 0 && TOKEN_CHAR_RE.test(expression[tableStart - 1]!)) {
    tableStart -= 1;
  }

  if (tableStart < bracketIndex) {
    const tableName = expression.slice(tableStart, bracketIndex);
    const table = findTableByName(options.tables, tableName);
    if (!table) return null;

    const currentRowQuery = getCurrentRowStructuredReferenceQuery(partial);
    if (currentRowQuery !== null) {
      return {
        query: currentRowQuery,
        replaceStart: tableStart,
        replaceEnd: getReplaceEndForStructuredReference(expression, expressionCursor),
        table,
        mode: "explicitCurrentRow",
      };
    }

    if (partial.includes("[") || partial.includes("]")) return null;

    return {
      query: partial,
      replaceStart: tableStart,
      replaceEnd: getReplaceEndForStructuredReference(expression, expressionCursor),
      table,
      mode: "tableColumn",
    };
  }

  const currentRowQuery = getCurrentRowStructuredReferenceQuery(partial);
  if (currentRowQuery === null) return null;

  const table = findCurrentTable(options.tables, options.currentSheetId, options.currentCell);
  if (!table) return null;
  return {
    query: currentRowQuery,
    replaceStart: bracketIndex,
    replaceEnd: getReplaceEndForStructuredReference(expression, expressionCursor),
    table,
    mode: "implicitCurrentRow",
  };
}

function buildStructuredReferenceSpecifierCandidates(
  context: StructuredReferenceAutocompleteContext,
): SuggestionCandidate[] {
  if (context.mode !== "tableColumn" || !IDENTIFIER_RE.test(context.table.name.trim())) return [];

  return [
    {
      key: `structured-reference:${context.table.id}:this-row`,
      kind: "structuredReference" as const,
      label: "@ - This Row",
      detail: "",
      insertText: `${context.table.name}[@`,
      continueAutocomplete: true,
      preferredSearchKeys: [
        "@",
        "@ - THIS ROW",
        "THIS ROW",
      ].map(normalizeSearchKey),
      fallbackSearchKeys: [
        "#THISROW",
        "THISROW",
      ].map(normalizeSearchKey),
      labelSearchPriority: 1 as const,
      sortPriority: 0,
    },
    ...STRUCTURED_REFERENCE_AREA_SUGGESTIONS.map((specifier, index) => ({
      key: `structured-reference:${context.table.id}:${specifier.key}`,
      kind: "structuredReference" as const,
      label: specifier.label,
      detail: "",
      insertText: `${context.table.name}[${specifier.insertText}]`,
      preferredSearchKeys: specifier.searchKeys.map(normalizeSearchKey),
      fallbackSearchKeys: [],
      labelSearchPriority: 1 as const,
      sortPriority: 100 + index,
    })),
  ];
}

function buildStructuredReferenceCandidates(
  context: StructuredReferenceAutocompleteContext,
): SuggestionCandidate[] {
  const columns = context.table.columns.flatMap((column, index) => {
    const columnName = getStructuredReferenceColumnName(column.name);
    if (!columnName) return [];

    const insertText = context.mode === "implicitCurrentRow"
      ? formatCurrentRowColumnReference(column.name)
      : context.mode === "explicitCurrentRow"
        ? formatExplicitCurrentRowColumnReference(context.table, column.name)
        : formatTableColumnReference(context.table, column.name);
    if (!insertText) return [];

    const keyMode = context.mode === "implicitCurrentRow" ? "currentRow" : context.mode;
    return [{
      key: `table-column:${context.table.id}:${column.id}:${keyMode}`,
      kind: "tableColumn" as const,
      label: columnName,
      detail: "",
      insertText,
      preferredSearchKeys: [
        normalizeSearchKey(column.name),
        normalizeSearchKey(insertText),
      ],
      fallbackSearchKeys: [],
      labelSearchPriority: 1 as const,
      sortPriority: context.mode === "tableColumn" ? 10 + index : index,
    }];
  });

  return [
    ...buildStructuredReferenceSpecifierCandidates(context),
    ...columns,
  ];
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

function rankCandidates(
  query: string,
  candidates: SuggestionCandidate[],
  limit: number,
): FormulaAutocompleteSuggestion[] {
  return candidates
    .map((candidate) => ({
      candidate,
      rank: getCandidateRank(query, candidate),
    }))
    .filter((entry): entry is { candidate: SuggestionCandidate; rank: number } => entry.rank !== null)
    .sort((left, right) =>
      left.rank - right.rank
      || SUGGESTION_KIND_PRIORITY[left.candidate.kind] - SUGGESTION_KIND_PRIORITY[right.candidate.kind]
      || (left.candidate.sortPriority ?? 0) - (right.candidate.sortPriority ?? 0)
      || left.candidate.label.length - right.candidate.label.length
      || left.candidate.label.localeCompare(right.candidate.label)
    )
    .slice(0, limit)
    .map(({ candidate }) => ({
      key: candidate.key,
      kind: candidate.kind,
      label: candidate.label,
      detail: candidate.detail,
      ...(candidate.insertText ? { insertText: candidate.insertText } : {}),
      ...(candidate.continueAutocomplete ? { continueAutocomplete: candidate.continueAutocomplete } : {}),
    }));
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
  // Tokenize through the caret so open strings use the same doubled-quote and
  // literal-backslash rules as evaluation, even when the draft is unfinished.
  try {
    tokenize(expression.slice(0, expressionCursor), options);
  } catch (error) {
    if (error instanceof Error && error.message.startsWith("Unterminated string at position ")) return null;
    // Other incomplete tokens (such as table brackets) still support completion.
  }
  const limit = options.limit ?? DEFAULT_SUGGESTION_LIMIT;
  const structuredContext = getStructuredReferenceAutocompleteContext(
    expression,
    expressionCursor,
    options,
  );
  if (structuredContext) {
    const suggestions = rankCandidates(
      structuredContext.query,
      buildStructuredReferenceCandidates(structuredContext),
      limit,
    );
    if (suggestions.length === 0) return null;

    return {
      query: structuredContext.query,
      replaceStart: parts.prefixIndex + 1 + structuredContext.replaceStart,
      replaceEnd: parts.prefixIndex + 1 + structuredContext.replaceEnd,
      suggestions,
    };
  }

  const bounds = getTokenBounds(expression, expressionCursor);
  if (bounds.start === bounds.end) return null;

  const query = expression.slice(bounds.start, bounds.end);
  if (!IDENTIFIER_RE.test(query) || A1_CELL_REF_RE.test(query)) return null;

  const precedingChar = bounds.start > 0 ? expression[bounds.start - 1] : "";
  const followingChar = bounds.end < expression.length ? expression[bounds.end] : "";
  if (precedingChar === "!" || followingChar === "!") return null;

  const candidates = [
    ...buildFunctionCandidates(
      options.locale,
      options.functionLanguage,
      options.decimalSeparator,
      options.functionRegistry,
    ),
    ...buildNamedRangeCandidates(
      options.namedRanges ?? {},
      options.sheetNames,
      options.currentSheetId,
    ),
    ...buildTableNameCandidates(options.tables ?? {}, options.sheetNames),
  ];

  const ranked = rankCandidates(query, candidates, limit);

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
  const suggestionText = suggestion.insertText ?? suggestion.label;
  const inserted = shouldAppendOpenParen ? `${suggestionText}(` : suggestionText;
  const value = `${before}${inserted}${after}`;

  return {
    value,
    cursor: before.length + inserted.length,
  };
}
