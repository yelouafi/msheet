import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import type { EvalContext } from "../evaluator";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isNumericValue } from "../../numeric";
import { getCountArg } from "./shared";
import {
  createReferenceValue,
  isReferenceValue,
  type FormulaResult,
  type FormulaReferenceValue,
} from "../reference-value";

type ReferenceData = FormulaReferenceValue;

type MatchMode = -1 | 0 | 1;
type XMatchMode = -1 | 0 | 1 | 2;
type SearchMode = -2 | -1 | 1 | 2;

function resolveReferenceData(
  arg: ASTNode,
  ctx: EvalContext,
): ReferenceData | SpreadsheetError {
  if (arg.type === "cellRef") {
    const sheet = arg.ref.sheet ?? ctx.currentSheet;
    return createReferenceValue({
      sheet,
      startRow: arg.ref.row,
      startCol: arg.ref.col,
      height: 1,
      width: 1,
      values: ctx.getRangeValues(
        sheet,
        arg.ref.row,
        arg.ref.col,
        arg.ref.row,
        arg.ref.col,
      ),
    });
  }

  if (arg.type === "range") {
    const sheet = arg.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(arg.start.row, arg.end.row);
    const endRow = Math.max(arg.start.row, arg.end.row);
    const startCol = Math.min(arg.start.col, arg.end.col);
    const endCol = Math.max(arg.start.col, arg.end.col);
    return createReferenceValue({
      sheet,
      startRow,
      startCol,
      height: (endRow - startRow) + 1,
      width: (endCol - startCol) + 1,
      values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
    });
  }

  return new SpreadsheetError(ErrorType.VALUE);
}

function resolveReferenceOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ReferenceData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return ref;

  const value = evaluate(arg, ctx);
  return isReferenceValue(value) ? value : new SpreadsheetError(ErrorType.VALUE);
}

function getCurrentCellIndex(
  ctx: EvalContext,
  axis: "row" | "col",
): number | SpreadsheetError {
  const currentCell = ctx.currentCell;
  if (!currentCell) return new SpreadsheetError(ErrorType.VALUE);
  return axis === "row" ? currentCell.row : currentCell.col;
}

function getReferenceTopLeft(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): { row: number; col: number } | SpreadsheetError {
  const ref = resolveReferenceOperand(arg, ctx, evaluate);
  if (isError(ref)) return ref;
  return {
    row: ref.startRow,
    col: ref.startCol,
  };
}

function getLookupVector(
  ref: ReferenceData,
): CellValue[] | SpreadsheetError {
  if (ref.height === 1) return ref.values[0] ?? [];
  if (ref.width === 1) return ref.values.map((row) => row[0] ?? null);
  return new SpreadsheetError(ErrorType.VALUE);
}

function getLookupVectorOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): CellValue[] | SpreadsheetError {
  const ref = resolveReferenceOperand(arg, ctx, evaluate);
  if (isError(ref)) return ref;
  return getLookupVector(ref);
}

function sliceReferenceData(
  ref: ReferenceData,
  rowIndex: number,
  colIndex: number,
  height: number,
  width: number,
): ReferenceData | SpreadsheetError {
  if (rowIndex < 1 || colIndex < 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if ((rowIndex + height - 1) > ref.height || (colIndex + width - 1) > ref.width) {
    return new SpreadsheetError(ErrorType.REF);
  }

  return createReferenceValue({
    sheet: ref.sheet,
    startRow: ref.startRow + rowIndex - 1,
    startCol: ref.startCol + colIndex - 1,
    height,
    width,
    values: ref.values
      .slice(rowIndex - 1, rowIndex - 1 + height)
      .map((row) => row.slice(colIndex - 1, colIndex - 1 + width)),
  });
}

function getPositiveIndexArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError | null {
  if (!arg) return null;
  const index = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(index)) return index;
  if (index < 0) return new SpreadsheetError(ErrorType.VALUE);
  return index;
}

function getMatchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): MatchMode | SpreadsheetError {
  if (!arg) return 1;
  const raw = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getXMatchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): XMatchMode | SpreadsheetError {
  if (!arg) return 0;
  const raw = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getSearchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): SearchMode | SpreadsheetError {
  if (!arg) return 1;
  const raw = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -2 || raw === -1 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function isBlankValue(value: FormulaResult): boolean {
  return value === null || value === "";
}

function toLookupNumber(value: FormulaResult, ctx: EvalContext): number | null {
  if (typeof value === "number") return value;
  if (isNumericValue(value)) return ctx.numeric.toApproxNumber(value);
  return null;
}

function compileWildcardPattern(pattern: string): RegExp {
  let source = "^";
  for (let index = 0; index < pattern.length; index++) {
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
  for (let index = 0; index < text.length; index++) {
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
  vector: FormulaResult[],
  ctx: EvalContext,
  direction: -1 | 1,
  allowWildcards: boolean,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  if (direction === 1) {
    for (let index = 0; index < vector.length; index++) {
      if (valuesEqualExact(lookupValue, vector[index], ctx, { allowWildcards })) {
        return index;
      }
    }
  } else {
    for (let index = vector.length - 1; index >= 0; index--) {
      if (valuesEqualExact(lookupValue, vector[index], ctx, { allowWildcards })) {
        return index;
      }
    }
  }

  return new SpreadsheetError(ErrorType.NA);
}

function findNearestMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  mode: -1 | 1,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  let bestIndex = -1;
  for (let index = 0; index < vector.length; index++) {
    const candidate = vector[index];
    const comparison = compareLookupValues(candidate, lookupValue, ctx);
    if (comparison === null || comparison === 0) continue;

    if (mode === -1 && comparison < 0) {
      if (bestIndex < 0) {
        bestIndex = index;
        continue;
      }
      const bestComparison = compareLookupValues(candidate, vector[bestIndex], ctx);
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
      const bestComparison = compareLookupValues(candidate, vector[bestIndex], ctx);
      if (bestComparison !== null && bestComparison < 0) {
        bestIndex = index;
      }
    }
  }

  return bestIndex >= 0 ? bestIndex : new SpreadsheetError(ErrorType.NA);
}

function findXMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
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

  return findNearestMatchIndex(lookupValue, vector, matchMode, ctx);
}

function compareLookupValues(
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

function findMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  mode: MatchMode,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  if (mode === 0) {
    for (let index = 0; index < vector.length; index++) {
      if (valuesEqualExact(lookupValue, vector[index], ctx)) {
        return index;
      }
    }
    return new SpreadsheetError(ErrorType.NA);
  }

  let bestIndex = -1;
  for (let index = 0; index < vector.length; index++) {
    const candidate = vector[index];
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

function isApproximateLookup(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): boolean | SpreadsheetError {
  if (!arg) return true;
  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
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

export const LOOKUP_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "choose",
    canonicalName: "CHOOSE",
    category: "lookup",
    localizedNames: {
      en: ["CHOOSE"],
      fr: ["CHOISIR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);
      const index = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(index)) return index;
      if (index < 1 || index >= args.length) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveReferenceData(args[index], ctx);
      if (!isError(ref)) return ref as unknown as CellValue;
      return evaluate(args[index], ctx);
    },
  },
  {
    id: "row",
    canonicalName: "ROW",
    category: "lookup",
    localizedNames: {
      en: ["ROW"],
      fr: ["LIGNE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length > 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args.length === 0) {
        const row = getCurrentCellIndex(ctx, "row");
        return isError(row) ? row : ctx.numeric.fromNumber(row + 1);
      }
      const ref = getReferenceTopLeft(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.row + 1);
    },
  },
  {
    id: "rows",
    canonicalName: "ROWS",
    category: "lookup",
    localizedNames: {
      en: ["ROWS"],
      fr: ["LIGNES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveReferenceOperand(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.height);
    },
  },
  {
    id: "column",
    canonicalName: "COLUMN",
    category: "lookup",
    localizedNames: {
      en: ["COLUMN"],
      fr: ["COLONNE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length > 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args.length === 0) {
        const col = getCurrentCellIndex(ctx, "col");
        return isError(col) ? col : ctx.numeric.fromNumber(col + 1);
      }
      const ref = getReferenceTopLeft(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.col + 1);
    },
  },
  {
    id: "columns",
    canonicalName: "COLUMNS",
    category: "lookup",
    localizedNames: {
      en: ["COLUMNS"],
      fr: ["COLONNES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveReferenceOperand(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.width);
    },
  },
  {
    id: "index",
    canonicalName: "INDEX",
    category: "lookup",
    localizedNames: {
      en: ["INDEX"],
      fr: ["INDEX"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const ref = resolveReferenceOperand(args[0], ctx, evaluate);
      if (isError(ref)) return ref;

      let rowIndex = getPositiveIndexArg(args[1], ctx, evaluate);
      if (isError(rowIndex)) return rowIndex;
      let colIndex = getPositiveIndexArg(args[2], ctx, evaluate);
      if (isError(colIndex)) return colIndex;

      const hasColumnArg = args.length >= 3;
      if (!hasColumnArg) {
        if (ref.height === 1) {
          colIndex = rowIndex ?? 1;
          rowIndex = 1;
        } else if (ref.width === 1) {
          rowIndex ??= 1;
          colIndex = 1;
        } else {
          rowIndex ??= 1;
          colIndex = 0;
        }
      } else {
        rowIndex ??= 1;
        colIndex ??= 1;
      }

      if (rowIndex === 0 && colIndex === 0) {
        return ref as unknown as CellValue;
      }
      if (rowIndex === 0) {
        const columnRef = sliceReferenceData(ref, 1, colIndex, ref.height, 1);
        return isError(columnRef) ? columnRef : columnRef as unknown as CellValue;
      }
      if (colIndex === 0) {
        const rowRef = sliceReferenceData(ref, rowIndex, 1, 1, ref.width);
        return isError(rowRef) ? rowRef : rowRef as unknown as CellValue;
      }

      const cellRef = sliceReferenceData(ref, rowIndex, colIndex, 1, 1);
      return isError(cellRef) ? cellRef : cellRef as unknown as CellValue;
    },
  },
  {
    id: "match",
    canonicalName: "MATCH",
    category: "lookup",
    localizedNames: {
      en: ["MATCH"],
      fr: ["EQUIV"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const vector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(vector)) return vector;

      const mode = getMatchMode(args[2], ctx, evaluate);
      if (isError(mode)) return mode;

      const lookupValue = evaluate(args[0], ctx);
      const index = findMatchIndex(lookupValue, vector, mode, ctx);
      return isError(index) ? index : ctx.numeric.fromNumber(index + 1);
    },
  },
  {
    id: "vlookup",
    canonicalName: "VLOOKUP",
    category: "lookup",
    localizedNames: {
      en: ["VLOOKUP"],
      fr: ["RECHERCHEV"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const table = resolveReferenceOperand(args[1], ctx, evaluate);
      if (isError(table)) return table;

      const colIndex = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(colIndex)) return colIndex;
      if (colIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (colIndex > table.width) return new SpreadsheetError(ErrorType.REF);

      const approximate = isApproximateLookup(args[3], ctx, evaluate);
      if (isError(approximate)) return approximate;

      const lookupValue = evaluate(args[0], ctx);
      const vector = table.values.map((row) => row[0] ?? null);
      const matchIndex = findMatchIndex(lookupValue, vector, approximate ? 1 : 0, ctx);
      if (isError(matchIndex)) return matchIndex;

      return table.values[matchIndex]?.[colIndex - 1] ?? null;
    },
  },
  {
    id: "hlookup",
    canonicalName: "HLOOKUP",
    category: "lookup",
    localizedNames: {
      en: ["HLOOKUP"],
      fr: ["RECHERCHEH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const table = resolveReferenceOperand(args[1], ctx, evaluate);
      if (isError(table)) return table;

      const rowIndex = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(rowIndex)) return rowIndex;
      if (rowIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (rowIndex > table.height) return new SpreadsheetError(ErrorType.REF);

      const approximate = isApproximateLookup(args[3], ctx, evaluate);
      if (isError(approximate)) return approximate;

      const lookupValue = evaluate(args[0], ctx);
      const vector = table.values[0] ?? [];
      const matchIndex = findMatchIndex(lookupValue, vector, approximate ? 1 : 0, ctx);
      if (isError(matchIndex)) return matchIndex;

      return table.values[rowIndex - 1]?.[matchIndex] ?? null;
    },
  },
  {
    id: "xmatch",
    canonicalName: "XMATCH",
    category: "lookup",
    localizedNames: {
      en: ["XMATCH"],
      fr: ["EQUIVX"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const vector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(vector)) return vector;

      const matchMode = getXMatchMode(args[2], ctx, evaluate);
      if (isError(matchMode)) return matchMode;

      const searchMode = getSearchMode(args[3], ctx, evaluate);
      if (isError(searchMode)) return searchMode;

      const lookupValue = evaluate(args[0], ctx);
      const matchIndex = findXMatchIndex(lookupValue, vector, matchMode, searchMode, ctx);
      return isError(matchIndex) ? matchIndex : ctx.numeric.fromNumber(matchIndex + 1);
    },
  },
  {
    id: "xlookup",
    canonicalName: "XLOOKUP",
    category: "lookup",
    localizedNames: {
      en: ["XLOOKUP"],
      fr: ["RECHERCHEX"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 6) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const lookupVector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(lookupVector)) return lookupVector;

      const returnVector = getLookupVectorOperand(args[2], ctx, evaluate);
      if (isError(returnVector)) return returnVector;
      if (lookupVector.length !== returnVector.length) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const matchMode = getXMatchMode(args[4], ctx, evaluate);
      if (isError(matchMode)) return matchMode;

      const searchMode = getSearchMode(args[5], ctx, evaluate);
      if (isError(searchMode)) return searchMode;

      const lookupValue = evaluate(args[0], ctx);
      const matchIndex = findXMatchIndex(lookupValue, lookupVector, matchMode, searchMode, ctx);
      if (isError(matchIndex)) {
        if (matchIndex.type === ErrorType.NA && args[3]) {
          return evaluate(args[3], ctx);
        }
        return matchIndex;
      }

      return returnVector[matchIndex] ?? null;
    },
  },
];
