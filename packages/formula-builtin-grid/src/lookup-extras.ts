import type { ASTNode } from "@msheet/formula/ast";
import type { CellValue } from "@msheet/core/types";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { coerceScalarToNumeric } from "@msheet/formula/coercion";
import {
  isArrayLikeValue,
  isReferenceValue,
  type FormulaReferenceValue,
  type FormulaResult,
} from "@msheet/formula/reference-value";

type LookupCtx = Parameters<FormulaFunctionDefinition["impl"]>[1];

interface ArrayLikeSnapshot {
  height: number;
  width: number;
  values: CellValue[][];
}

function toArrayLike(
  node: ASTNode,
  ctx: LookupCtx,
  evaluate: (n: ASTNode, c: EvalContext) => FormulaResult,
): ArrayLikeSnapshot | SpreadsheetError {
  if (node.type === "range") {
    const sheet = node.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(node.start.row, node.end.row);
    const endRow = Math.max(node.start.row, node.end.row);
    const startCol = Math.min(node.start.col, node.end.col);
    const endCol = Math.max(node.start.col, node.end.col);
    return {
      height: endRow - startRow + 1,
      width: endCol - startCol + 1,
      values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
    };
  }
  if (node.type === "cellRef") {
    const sheet = node.ref.sheet ?? ctx.currentSheet;
    return {
      height: 1,
      width: 1,
      values: ctx.getRangeValues(
        sheet,
        node.ref.row,
        node.ref.col,
        node.ref.row,
        node.ref.col,
      ),
    };
  }
  const value = evaluate(node, ctx);
  if (isError(value)) return value;
  if (isArrayLikeValue(value)) {
    return {
      height: value.height,
      width: value.width,
      values: value.values,
    };
  }
  return {
    height: 1,
    width: 1,
    values: [[value as CellValue]],
  };
}

function compareLookup(
  lookupValue: CellValue,
  candidate: CellValue,
  ctx: LookupCtx,
): number | null {
  if (candidate === null || candidate === "") return null;
  if (isError(candidate)) return null;

  if (
    typeof lookupValue === "number"
    || (lookupValue !== null
      && typeof lookupValue === "object"
      && !isError(lookupValue))
  ) {
    const l = coerceScalarToNumeric(lookupValue, ctx.numeric);
    const c = coerceScalarToNumeric(candidate, ctx.numeric);
    if (isError(l) || isError(c)) return null;
    return ctx.numeric.toApproxNumber(l) - ctx.numeric.toApproxNumber(c);
  }

  if (typeof lookupValue === "string" && typeof candidate === "string") {
    const lv = lookupValue.toLowerCase();
    const cv = candidate.toLowerCase();
    return lv < cv ? -1 : lv > cv ? 1 : 0;
  }

  if (typeof lookupValue === "boolean" && typeof candidate === "boolean") {
    return (lookupValue ? 1 : 0) - (candidate ? 1 : 0);
  }

  return null;
}

function extractVector(
  source: ArrayLikeSnapshot,
): { values: CellValue[]; orientation: "row" | "col" } | null {
  if (source.height === 1) {
    return {
      values: source.values[0] ?? [],
      orientation: "row",
    };
  }
  if (source.width === 1) {
    return {
      values: source.values.map((row) => row[0] ?? null),
      orientation: "col",
    };
  }
  return null;
}

function findLookupIndex(
  lookupValue: CellValue,
  vector: CellValue[],
  ctx: LookupCtx,
): number {
  let matchedIndex = -1;
  for (let i = 0; i < vector.length; i++) {
    const cmp = compareLookup(lookupValue, vector[i] ?? null, ctx);
    if (cmp === null) continue;
    if (cmp >= 0) {
      matchedIndex = i;
    }
  }
  return matchedIndex;
}

const GRID_EXTRAS: FormulaFunctionDefinition[] = [
  {
    id: "lookup",
    canonicalName: "LOOKUP",
    category: "lookup",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const lookupValueResult = evaluate(args[0], ctx);
      if (isError(lookupValueResult)) return lookupValueResult;
      const lookupValue: CellValue = isArrayLikeValue(lookupValueResult)
        ? lookupValueResult.values[0]?.[0] ?? null
        : (lookupValueResult as CellValue);

      const secondArg = toArrayLike(args[1], ctx, evaluate);
      if (isError(secondArg)) return secondArg;

      if (args.length === 3) {
        // Vector form: both arguments must be 1D (single row or column).
        const lookupVectorInfo = extractVector(secondArg);
        if (!lookupVectorInfo) {
          return new SpreadsheetError(ErrorType.NA);
        }

        const resultArg = toArrayLike(args[2], ctx, evaluate);
        if (isError(resultArg)) return resultArg;

        const resultVectorInfo = extractVector(resultArg);
        if (!resultVectorInfo) {
          return new SpreadsheetError(ErrorType.NA);
        }

        if (lookupVectorInfo.values.length !== resultVectorInfo.values.length) {
          return new SpreadsheetError(ErrorType.NA);
        }

        const matchIndex = findLookupIndex(
          lookupValue,
          lookupVectorInfo.values,
          ctx,
        );
        if (matchIndex < 0) return new SpreadsheetError(ErrorType.NA);

        const result = resultVectorInfo.values[matchIndex];
        if (result === undefined) return new SpreadsheetError(ErrorType.NA);
        return result ?? null;
      }

      // Array form: 2 args.
      const { height, width, values } = secondArg;
      if (height === 0 || width === 0) {
        return new SpreadsheetError(ErrorType.NA);
      }

      // Vertical (taller or square): search first column, return last column.
      // Horizontal (wider): search first row, return last row.
      const vertical = height >= width;
      const lookupValues: CellValue[] = vertical
        ? values.map((row) => row[0] ?? null)
        : values[0] ?? [];

      const matchIndex = findLookupIndex(lookupValue, lookupValues, ctx);
      if (matchIndex < 0) return new SpreadsheetError(ErrorType.NA);

      if (vertical) {
        const lastCol = width - 1;
        const row = values[matchIndex];
        if (!row) return new SpreadsheetError(ErrorType.NA);
        return row[lastCol] ?? null;
      }
      const lastRow = height - 1;
      const rowValues = values[lastRow];
      if (!rowValues) return new SpreadsheetError(ErrorType.NA);
      return rowValues[matchIndex] ?? null;
    },
  },
  {
    id: "formulatext",
    canonicalName: "FORMULATEXT",
    category: "lookup",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);

      const node = args[0];
      let reference: FormulaReferenceValue | null = null;
      if (node.type === "cellRef") {
        reference = {
          kind: "reference",
          sheet: node.ref.sheet ?? ctx.currentSheet,
          startRow: node.ref.row,
          startCol: node.ref.col,
          height: 1,
          width: 1,
          values: [[null]],
        };
      } else if (node.type === "range") {
        reference = {
          kind: "reference",
          sheet: node.start.sheet ?? ctx.currentSheet,
          startRow: Math.min(node.start.row, node.end.row),
          startCol: Math.min(node.start.col, node.end.col),
          height: 1,
          width: 1,
          values: [[null]],
        };
      } else {
        const value = evaluate(node, ctx);
        if (isError(value)) return value;
        if (isReferenceValue(value)) {
          reference = value;
        } else {
          return new SpreadsheetError(ErrorType.VALUE);
        }
      }

      const input = ctx.getCellInput?.(
        reference.sheet,
        reference.startRow,
        reference.startCol,
      );
      if (typeof input !== "string" || !/^\s*=/.test(input)) {
        return new SpreadsheetError(ErrorType.NA);
      }
      return input;
    },
  },
];

export const GRID_EXTRAS_FUNCTIONS = GRID_EXTRAS;
export const REFERENCE_EXTRAS_FUNCTIONS = GRID_EXTRAS;
export const LOOKUP_EXTRAS_FUNCTIONS = GRID_EXTRAS;
