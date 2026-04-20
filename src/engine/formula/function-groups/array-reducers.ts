import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type { EvalContext } from "../evaluator";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceScalarToNumeric } from "../coercion";
import {
  createArrayValue,
  isArrayLikeValue,
  type FormulaResult,
} from "../reference-value";
import { getCountArg } from "./shared";

type EvaluateFn = (node: ASTNode, ctx: EvalContext) => FormulaResult;

interface ResolvedMatrix {
  height: number;
  width: number;
  values: CellValue[][];
}

/**
 * Resolve an AST node into a 2D matrix. Accepts ranges, cell refs, array
 * constants, scalars, and any expression producing an array-like value.
 * Scalar inputs are treated as a 1x1 matrix.
 */
function resolveMatrix(
  node: ASTNode,
  ctx: EvalContext,
  evaluate: EvaluateFn,
): ResolvedMatrix | SpreadsheetError {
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
    return { height: value.height, width: value.width, values: value.values };
  }
  return { height: 1, width: 1, values: [[value as CellValue]] };
}

/**
 * Iterate a matrix in row-major order. Short-circuit when the visitor
 * returns a SpreadsheetError.
 */
function forEachRowMajor(
  matrix: ResolvedMatrix,
  visit: (cell: CellValue) => SpreadsheetError | void,
): SpreadsheetError | void {
  for (let r = 0; r < matrix.height; r++) {
    const row = matrix.values[r] ?? [];
    for (let c = 0; c < matrix.width; c++) {
      const cell = c < row.length ? row[c] : null;
      const normalized = cell === undefined ? null : cell;
      const outcome = visit(normalized);
      if (outcome instanceof SpreadsheetError) return outcome;
    }
  }
}

/**
 * Collect a flat list of cells from a matrix in row-major order.
 */
function flattenMatrix(matrix: ResolvedMatrix): CellValue[] {
  const collected: CellValue[] = [];
  forEachRowMajor(matrix, (cell) => {
    collected.push(cell);
  });
  return collected;
}

/**
 * Build the SUMX* family runner.  `combine` receives the pairwise
 * (x, y) numeric values (already coerced to plain numbers) and returns
 * the per-term contribution.  Skip pairs where either side is blank or text.
 */
function sumXPairwise(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
  combine: (x: number, y: number) => number,
): FormulaResult {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

  const xMatrix = resolveMatrix(args[0], ctx, evaluate);
  if (isError(xMatrix)) return xMatrix;
  const yMatrix = resolveMatrix(args[1], ctx, evaluate);
  if (isError(yMatrix)) return yMatrix;

  const xs = flattenMatrix(xMatrix);
  const ys = flattenMatrix(yMatrix);
  if (xs.length !== ys.length) return new SpreadsheetError(ErrorType.NA);

  let total = 0;
  for (let i = 0; i < xs.length; i++) {
    const xCell = xs[i];
    const yCell = ys[i];
    if (isError(xCell)) return xCell;
    if (isError(yCell)) return yCell;
    // Excel rule: pair is ignored if either side is blank or text.
    if (
      xCell === null
      || yCell === null
      || typeof xCell === "string"
      || typeof yCell === "string"
    ) {
      continue;
    }

    const xNum = coerceScalarToNumeric(xCell, ctx.numeric);
    if (isError(xNum)) return xNum;
    const yNum = coerceScalarToNumeric(yCell, ctx.numeric);
    if (isError(yNum)) return yNum;
    const x = ctx.numeric.toApproxNumber(xNum);
    const y = ctx.numeric.toApproxNumber(yNum);
    total += combine(x, y);
  }
  return ctx.numeric.fromNumber(total);
}

// ── Function definitions ──────────────────────────────────────────────────────

export const ARRAY_REDUCERS_FUNCTIONS: FormulaFunctionDefinition[] = [
  // ARRAY_CONSTRAIN ---------------------------------------------------------
  {
    id: "array_constrain",
    canonicalName: "ARRAY_CONSTRAIN",
    category: "array",
    localizedNames: { en: ["ARRAY_CONSTRAIN"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);

      const source = resolveMatrix(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const numRows = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(numRows)) return numRows;
      const numCols = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(numCols)) return numCols;

      if (numRows < 1 || numCols < 1) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const outHeight = Math.min(numRows, source.height);
      const outWidth = Math.min(numCols, source.width);
      const values: CellValue[][] = [];
      for (let r = 0; r < outHeight; r++) {
        const srcRow = source.values[r] ?? [];
        const row: CellValue[] = [];
        for (let c = 0; c < outWidth; c++) {
          const cell = c < srcRow.length ? srcRow[c] : null;
          row.push(cell === undefined ? null : cell);
        }
        values.push(row);
      }

      if (outHeight === 1 && outWidth === 1) {
        return values[0]?.[0] ?? null;
      }
      return createArrayValue({ height: outHeight, width: outWidth, values });
    },
  },

  // FLATTEN -----------------------------------------------------------------
  {
    id: "flatten",
    canonicalName: "FLATTEN",
    category: "array",
    localizedNames: { en: ["FLATTEN"] },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);

      const collected: CellValue[] = [];
      for (const arg of args) {
        const matrix = resolveMatrix(arg, ctx, evaluate);
        if (isError(matrix)) return matrix;
        forEachRowMajor(matrix, (cell) => {
          collected.push(cell);
        });
      }

      const values = collected.map((cell) => [cell]);
      return createArrayValue({
        height: collected.length,
        width: 1,
        values,
      });
    },
  },

  // FREQUENCY ---------------------------------------------------------------
  {
    id: "frequency",
    canonicalName: "FREQUENCY",
    category: "statistical",
    localizedNames: { en: ["FREQUENCY"], fr: ["FREQUENCE"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

      const dataMatrix = resolveMatrix(args[0], ctx, evaluate);
      if (isError(dataMatrix)) return dataMatrix;
      const binsMatrix = resolveMatrix(args[1], ctx, evaluate);
      if (isError(binsMatrix)) return binsMatrix;

      // Collect data numerics (skip blank/text/boolean per Excel rule;
      // propagate errors).
      const dataNumbers: number[] = [];
      const dataErr = forEachRowMajor(dataMatrix, (cell) => {
        if (isError(cell)) return cell;
        if (
          cell === null
          || cell === ""
          || typeof cell === "string"
          || typeof cell === "boolean"
        ) {
          return;
        }
        const numeric = coerceScalarToNumeric(cell, ctx.numeric);
        if (isError(numeric)) return numeric;
        dataNumbers.push(ctx.numeric.toApproxNumber(numeric));
      });
      if (dataErr instanceof SpreadsheetError) return dataErr;

      const binNumbers: number[] = [];
      const binsErr = forEachRowMajor(binsMatrix, (cell) => {
        if (isError(cell)) return cell;
        if (
          cell === null
          || cell === ""
          || typeof cell === "string"
          || typeof cell === "boolean"
        ) {
          return;
        }
        const numeric = coerceScalarToNumeric(cell, ctx.numeric);
        if (isError(numeric)) return numeric;
        binNumbers.push(ctx.numeric.toApproxNumber(numeric));
      });
      if (binsErr instanceof SpreadsheetError) return binsErr;

      // Sort bin thresholds ascending for counting.
      const sortedBins = [...binNumbers].sort((a, b) => a - b);
      const counts: number[] = new Array(sortedBins.length + 1).fill(0);
      for (const value of dataNumbers) {
        let placed = false;
        for (let i = 0; i < sortedBins.length; i++) {
          if (value <= sortedBins[i]) {
            counts[i] += 1;
            placed = true;
            break;
          }
        }
        if (!placed) counts[sortedBins.length] += 1;
      }

      const values: CellValue[][] = counts.map((count) => [
        ctx.numeric.fromNumber(count),
      ]);
      return createArrayValue({
        height: counts.length,
        width: 1,
        values,
      });
    },
  },

  // SUMX2MY2 ----------------------------------------------------------------
  {
    id: "sumx2my2",
    canonicalName: "SUMX2MY2",
    category: "math",
    localizedNames: { en: ["SUMX2MY2"], fr: ["SOMME.X2MY2"] },
    impl: (args, ctx, evaluate) =>
      sumXPairwise(args, ctx, evaluate, (x, y) => x * x - y * y),
  },

  // SUMX2PY2 ----------------------------------------------------------------
  {
    id: "sumx2py2",
    canonicalName: "SUMX2PY2",
    category: "math",
    localizedNames: { en: ["SUMX2PY2"], fr: ["SOMME.X2PY2"] },
    impl: (args, ctx, evaluate) =>
      sumXPairwise(args, ctx, evaluate, (x, y) => x * x + y * y),
  },

  // SUMXMY2 -----------------------------------------------------------------
  {
    id: "sumxmy2",
    canonicalName: "SUMXMY2",
    category: "math",
    localizedNames: { en: ["SUMXMY2"], fr: ["SOMME.XMY2"] },
    impl: (args, ctx, evaluate) =>
      sumXPairwise(args, ctx, evaluate, (x, y) => (x - y) * (x - y)),
  },
];
