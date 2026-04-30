import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import type { ASTNode } from "./ast";
import type { EvalContext } from "./eval-context";
import { getCountArg } from "./function-groups/shared";
import {
  type ArrayLikeData,
  resolveArrayLikeOperand,
  sliceArrayLikeValue,
} from "./grid-runtime";
import { liftFormulaResults } from "./function-runner";
import type {
  FormulaArrayValue,
  FormulaReferenceValue,
  FormulaResult,
} from "./reference-value";

export type MatchMode = -1 | 0 | 1;
export type XMatchMode = -1 | 0 | 1 | 2;
export type SearchMode = -2 | -1 | 1 | 2;
export type LookupSearchSpec =
  | { kind: "match"; mode: MatchMode }
  | { kind: "xmatch"; matchMode: XMatchMode; searchMode: SearchMode };

function getLookupVector(
  ref: ArrayLikeData,
): CellValue[] | SpreadsheetError {
  if (ref.height === 1) return ref.values[0] ?? [];
  if (ref.width === 1) return ref.values.map((row) => row[0] ?? null);
  return new SpreadsheetError(ErrorType.VALUE);
}

export function getLookupVectorInfo(
  ref: ArrayLikeData,
): { values: CellValue[]; lookupAxis: "row" | "col" } | SpreadsheetError {
  if (ref.height === 1) {
    return {
      values: ref.values[0] ?? [],
      lookupAxis: "col",
    };
  }
  if (ref.width === 1) {
    return {
      values: ref.values.map((row) => row[0] ?? null),
      lookupAxis: "row",
    };
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

export function getLookupVectorOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): CellValue[] | SpreadsheetError {
  const ref = resolveArrayLikeOperand(arg, ctx, evaluate);
  if (isError(ref)) return ref;
  return getLookupVector(ref);
}

export function resolveXLookupReturnValue(
  returnArray: FormulaReferenceValue | FormulaArrayValue,
  lookupAxis: "row" | "col",
  lookupLength: number,
  matchIndex: number,
): FormulaResult | SpreadsheetError {
  if (lookupAxis === "row") {
    if (returnArray.height !== lookupLength) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    return sliceArrayLikeValue(returnArray, matchIndex + 1, 1, 1, returnArray.width);
  }

  if (returnArray.width !== lookupLength) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return sliceArrayLikeValue(returnArray, 1, matchIndex + 1, returnArray.height, 1);
}

function isMissingArg(arg: ASTNode | undefined): boolean {
  return !arg || arg.type === "omitted";
}

export function getScalarMatchMode(
  value: CellValue,
  ctx: EvalContext,
): MatchMode | SpreadsheetError {
  const raw = getCountArg(value, ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

export function getXMatchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): XMatchMode | SpreadsheetError {
  if (isMissingArg(arg)) return 0;
  const raw = getCountArg(evaluate(arg!, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

export function getScalarXMatchMode(
  value: CellValue,
  ctx: EvalContext,
): XMatchMode | SpreadsheetError {
  const raw = getCountArg(value, ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

export function getSearchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): SearchMode | SpreadsheetError {
  if (isMissingArg(arg)) return 1;
  const raw = getCountArg(evaluate(arg!, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -2 || raw === -1 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

export function getScalarSearchMode(
  value: CellValue,
  ctx: EvalContext,
): SearchMode | SpreadsheetError {
  const raw = getCountArg(value, ctx);
  if (isError(raw)) return raw;
  if (raw === -2 || raw === -1 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

export function isBlankValue(value: FormulaResult): boolean {
  return value === null || value === "";
}

export function toLookupNumber(value: FormulaResult, ctx: EvalContext): number | null {
  if (typeof value === "number") return value;
  if (isNumericValue(value)) return ctx.numeric.toApproxNumber(value);
  return null;
}

function compileWildcardPattern(pattern: string): RegExp {
  let source = "^";
  for (let index = 0; index < pattern.length; index += 1) {
    const char = pattern[index];
    if (char === "~") {
      const next = pattern[index + 1];
      if (next === "*" || next === "?" || next === "~") {
        source += escapeRegExp(next);
        index += 1;
        continue;
      }
      source += escapeRegExp(char);
      continue;
    }
    if (char === "*") {
      source += ".*";
      continue;
    }
    if (char === "?") {
      source += ".";
      continue;
    }
    source += escapeRegExp(char);
  }
  source += "$";
  return new RegExp(source, "i");
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function textHasWildcard(text: string): boolean {
  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (char === "~") {
      index += 1;
      continue;
    }
    if (char === "*" || char === "?") return true;
  }
  return false;
}

function valuesEqualExact(
  lookupValue: FormulaResult,
  candidate: FormulaResult,
  ctx: EvalContext,
  options: {
    allowWildcards?: boolean;
  } = {},
): boolean {
  const allowWildcards = options.allowWildcards ?? true;
  if (isError(candidate)) return false;
  if (isBlankValue(lookupValue)) return isBlankValue(candidate);

  const lookupNumber = toLookupNumber(lookupValue, ctx);
  const candidateNumber = toLookupNumber(candidate, ctx);
  if (lookupNumber !== null || candidateNumber !== null) {
    return lookupNumber !== null
      && candidateNumber !== null
      && lookupNumber === candidateNumber;
  }

  if (typeof lookupValue === "boolean" || typeof candidate === "boolean") {
    return typeof lookupValue === "boolean"
      && typeof candidate === "boolean"
      && lookupValue === candidate;
  }

  const lookupText = String(lookupValue ?? "");
  const candidateText = String(candidate ?? "");
  if (allowWildcards && textHasWildcard(lookupText)) {
    return compileWildcardPattern(lookupText).test(candidateText);
  }
  return lookupText.localeCompare(candidateText, undefined, { sensitivity: "accent" }) === 0;
}

function getSearchDirection(searchMode: SearchMode): -1 | 1 {
  return searchMode < 0 ? -1 : 1;
}

function findExactMatchIndex(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  ctx: EvalContext,
  direction: -1 | 1,
  allowWildcards: boolean,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  if (direction === 1) {
    for (let index = 0; index < vector.length; index += 1) {
      if (valuesEqualExact(lookupValue, vector[index] ?? null, ctx, { allowWildcards })) {
        return index;
      }
    }
  } else {
    for (let index = vector.length - 1; index >= 0; index -= 1) {
      if (valuesEqualExact(lookupValue, vector[index] ?? null, ctx, { allowWildcards })) {
        return index;
      }
    }
  }

  return new SpreadsheetError(ErrorType.NA);
}

function findNearestMatchIndex(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  mode: -1 | 1,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  let bestIndex = -1;
  for (let index = 0; index < vector.length; index += 1) {
    const candidate = vector[index] ?? null;
    const comparison = compareLookupValues(candidate, lookupValue, ctx);
    if (comparison === null || comparison === 0) continue;

    if (mode === -1 && comparison < 0) {
      if (bestIndex < 0) {
        bestIndex = index;
        continue;
      }
      const bestComparison = compareLookupValues(candidate, vector[bestIndex] ?? null, ctx);
      if (bestComparison !== null && bestComparison > 0) {
        bestIndex = index;
      }
      continue;
    }

    if (mode === 1 && comparison > 0) {
      if (bestIndex < 0) {
        bestIndex = index;
        continue;
      }
      const bestComparison = compareLookupValues(candidate, vector[bestIndex] ?? null, ctx);
      if (bestComparison !== null && bestComparison < 0) {
        bestIndex = index;
      }
    }
  }

  return bestIndex >= 0 ? bestIndex : new SpreadsheetError(ErrorType.NA);
}

function findNearestMatchBinary(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  mode: -1 | 1,
  ascending: boolean,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  let lo = 0;
  let hi = vector.length - 1;
  let best = -1;

  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const candidate = vector[mid] ?? null;
    const cmp = compareLookupValues(candidate, lookupValue, ctx);
    if (cmp === null) {
      if (ascending) hi = mid - 1; else lo = mid + 1;
      continue;
    }

    if (cmp === 0) {
      best = mid;
      if (ascending) {
        if (mode === -1) lo = mid + 1;
        else hi = mid - 1;
      } else {
        if (mode === -1) hi = mid - 1;
        else lo = mid + 1;
      }
      continue;
    }

    if (ascending) {
      if (cmp < 0) {
        if (mode === -1) best = mid;
        lo = mid + 1;
      } else {
        if (mode === 1) best = mid;
        hi = mid - 1;
      }
    } else if (cmp > 0) {
      if (mode === 1) best = mid;
      lo = mid + 1;
    } else {
      if (mode === -1) best = mid;
      hi = mid - 1;
    }
  }

  return best >= 0 ? best : new SpreadsheetError(ErrorType.NA);
}

function findXMatchIndex(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  matchMode: XMatchMode,
  searchMode: SearchMode,
  ctx: EvalContext,
): number | SpreadsheetError {
  const exact = findExactMatchIndex(
    lookupValue,
    vector,
    ctx,
    getSearchDirection(searchMode),
    matchMode === 2,
  );
  if (!isError(exact)) return exact;

  if (matchMode === 0 || matchMode === 2) {
    return exact;
  }

  if (searchMode === 2 || searchMode === -2) {
    return findNearestMatchBinary(
      lookupValue,
      vector,
      matchMode,
      searchMode === 2,
      ctx,
    );
  }

  return findNearestMatchIndex(lookupValue, vector, matchMode, ctx);
}

export function resolveLookupIndex(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  search: LookupSearchSpec,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (search.kind === "match") {
    return findMatchIndex(lookupValue, vector, search.mode, ctx);
  }

  return findXMatchIndex(
    lookupValue,
    vector,
    search.matchMode,
    search.searchMode,
    ctx,
  );
}

export function liftLookupIndexResult(
  values: readonly FormulaResult[],
  vector: readonly FormulaResult[],
  ctx: EvalContext,
  resolveSearch: (
    cells: readonly CellValue[],
    ctx: EvalContext,
  ) => LookupSearchSpec | SpreadsheetError,
): FormulaResult {
  return liftFormulaResults(values, (cells) => {
    const search = resolveSearch(cells, ctx);
    if (isError(search)) return search;

    const matchIndex = resolveLookupIndex(cells[0] ?? null, vector, search, ctx);
    return isError(matchIndex) ? matchIndex : ctx.numeric.fromNumber(matchIndex + 1);
  });
}

export function compareLookupValues(
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): number | null {
  if (isError(left) || isError(right)) return null;
  if (isBlankValue(left) && isBlankValue(right)) return 0;

  const leftNumber = toLookupNumber(left, ctx);
  const rightNumber = toLookupNumber(right, ctx);
  if (leftNumber !== null || rightNumber !== null) {
    if (leftNumber === null || rightNumber === null) return null;
    return leftNumber === rightNumber ? 0 : (leftNumber < rightNumber ? -1 : 1);
  }

  if (typeof left === "boolean" || typeof right === "boolean") {
    if (typeof left !== "boolean" || typeof right !== "boolean") return null;
    if (left === right) return 0;
    return left ? 1 : -1;
  }

  const leftText = String(left ?? "").toLocaleLowerCase();
  const rightText = String(right ?? "").toLocaleLowerCase();
  return leftText === rightText ? 0 : (leftText < rightText ? -1 : 1);
}

export function findMatchIndex(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  mode: MatchMode,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  if (mode === 0) {
    for (let index = 0; index < vector.length; index += 1) {
      if (valuesEqualExact(lookupValue, vector[index] ?? null, ctx)) {
        return index;
      }
    }
    return new SpreadsheetError(ErrorType.NA);
  }

  let bestIndex = -1;
  for (let index = 0; index < vector.length; index += 1) {
    const candidate = vector[index] ?? null;
    const comparison = compareLookupValues(candidate, lookupValue, ctx);
    if (comparison === null) continue;

    if (mode === 1) {
      if (comparison <= 0) {
        bestIndex = index;
        continue;
      }
      break;
    }

    if (comparison >= 0) {
      bestIndex = index;
      continue;
    }
    break;
  }

  return bestIndex >= 0 ? bestIndex : new SpreadsheetError(ErrorType.NA);
}

export function isApproximateLookupValue(
  value: CellValue,
  ctx: EvalContext,
): boolean {
  if (value === null || value === "") return false;
  if (typeof value === "boolean") return value;

  const numeric = toLookupNumber(value, ctx);
  if (numeric !== null) return numeric !== 0;

  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();
    if (normalized === "false" || normalized === "0") return false;
    return true;
  }

  return true;
}
