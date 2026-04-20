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

type EvaluateFn = (node: ASTNode, ctx: EvalContext) => FormulaResult;

interface NumericMatrix {
  height: number;
  width: number;
  values: number[][];
}

/**
 * Resolve an AST node into a rectangular matrix of plain numbers.
 * Accepts ranges, cell refs, array constants, and any expression that
 * evaluates to an array-like value.  Errors are returned for non-numeric
 * cells (including blanks) and for any upstream error.
 */
function resolveMatrixOfNumbers(
  node: ASTNode,
  ctx: EvalContext,
  evaluate: EvaluateFn,
): NumericMatrix | SpreadsheetError {
  let matrix: { height: number; width: number; values: CellValue[][] };
  if (node.type === "range") {
    const sheet = node.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(node.start.row, node.end.row);
    const endRow = Math.max(node.start.row, node.end.row);
    const startCol = Math.min(node.start.col, node.end.col);
    const endCol = Math.max(node.start.col, node.end.col);
    matrix = {
      height: endRow - startRow + 1,
      width: endCol - startCol + 1,
      values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
    };
  } else if (node.type === "cellRef") {
    const sheet = node.ref.sheet ?? ctx.currentSheet;
    matrix = {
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
  } else {
    const value = evaluate(node, ctx);
    if (isError(value)) return value;
    if (!isArrayLikeValue(value)) {
      // Scalar: treat as 1x1 for flexibility.
      const coerced = coerceScalarToNumeric(value as CellValue, ctx.numeric);
      if (isError(coerced)) return coerced;
      return {
        height: 1,
        width: 1,
        values: [[ctx.numeric.toApproxNumber(coerced)]],
      };
    }
    matrix = { height: value.height, width: value.width, values: value.values };
  }

  const numbers: number[][] = [];
  for (let r = 0; r < matrix.height; r++) {
    const row: number[] = [];
    const srcRow = matrix.values[r] ?? [];
    for (let c = 0; c < matrix.width; c++) {
      const cell = c < srcRow.length ? srcRow[c] ?? null : null;
      if (cell === null || cell === "") {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      if (isError(cell)) return cell;
      if (typeof cell === "string" || typeof cell === "boolean") {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const num = coerceScalarToNumeric(cell, ctx.numeric);
      if (isError(num)) return num;
      const approx = ctx.numeric.toApproxNumber(num);
      if (!Number.isFinite(approx)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      row.push(approx);
    }
    numbers.push(row);
  }
  return { height: matrix.height, width: matrix.width, values: numbers };
}

/**
 * Normalize a computed floating-point value to eliminate trailing noise
 * from matrix arithmetic (e.g. 0.6000000000000001 → 0.6).  Rounds to
 * 1e-12 which is well inside double-precision headroom while removing
 * the LSB jitter that plagues exact-rational outputs.
 */
function normalizeFp(value: number): number {
  if (!Number.isFinite(value)) return value;
  if (value === 0) return 0;
  return Math.round(value * 1e12) / 1e12;
}

/** Determinant via LU decomposition with partial pivoting. */
function determinant(M: number[][]): number {
  const n = M.length;
  const A = M.map((row) => row.slice());
  let sign = 1;
  for (let i = 0; i < n; i++) {
    let max = Math.abs(A[i][i]);
    let pivot = i;
    for (let k = i + 1; k < n; k++) {
      const v = Math.abs(A[k][i]);
      if (v > max) {
        max = v;
        pivot = k;
      }
    }
    if (max === 0) return 0;
    if (pivot !== i) {
      [A[i], A[pivot]] = [A[pivot], A[i]];
      sign = -sign;
    }
    for (let k = i + 1; k < n; k++) {
      const f = A[k][i] / A[i][i];
      for (let j = i; j < n; j++) {
        A[k][j] -= f * A[i][j];
      }
    }
  }
  let det = sign;
  for (let i = 0; i < n; i++) det *= A[i][i];
  return det;
}

/** Inverse via Gauss-Jordan with partial pivoting. Returns null if singular. */
function inverse(M: number[][]): number[][] | null {
  const n = M.length;
  const A: number[][] = M.map((row, i) => {
    const augmented = row.slice();
    for (let j = 0; j < n; j++) augmented.push(i === j ? 1 : 0);
    return augmented;
  });

  for (let i = 0; i < n; i++) {
    let max = Math.abs(A[i][i]);
    let pivot = i;
    for (let k = i + 1; k < n; k++) {
      const v = Math.abs(A[k][i]);
      if (v > max) {
        max = v;
        pivot = k;
      }
    }
    if (max < 1e-14) return null;
    if (pivot !== i) {
      [A[i], A[pivot]] = [A[pivot], A[i]];
    }
    const p = A[i][i];
    for (let j = 0; j < 2 * n; j++) A[i][j] /= p;
    for (let k = 0; k < n; k++) {
      if (k === i) continue;
      const f = A[k][i];
      if (f === 0) continue;
      for (let j = 0; j < 2 * n; j++) {
        A[k][j] -= f * A[i][j];
      }
    }
  }

  return A.map((row) => row.slice(n));
}

// ── Function definitions ──────────────────────────────────────────────────────

export const MATRIX_ALGEBRA_FUNCTIONS: FormulaFunctionDefinition[] = [
  // MMULT -------------------------------------------------------------------
  {
    id: "mmult",
    canonicalName: "MMULT",
    category: "array",
    localizedNames: { en: ["MMULT"], fr: ["PRODUITMAT"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

      const a = resolveMatrixOfNumbers(args[0], ctx, evaluate);
      if (isError(a)) return a;
      const b = resolveMatrixOfNumbers(args[1], ctx, evaluate);
      if (isError(b)) return b;

      if (a.width !== b.height) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const m = a.height;
      const k = a.width;
      const n = b.width;
      const values: CellValue[][] = [];
      for (let i = 0; i < m; i++) {
        const row: CellValue[] = [];
        for (let j = 0; j < n; j++) {
          let sum = 0;
          for (let p = 0; p < k; p++) {
            sum += a.values[i][p] * b.values[p][j];
          }
          if (!Number.isFinite(sum)) {
            return new SpreadsheetError(ErrorType.NUM);
          }
          row.push(ctx.numeric.fromNumber(normalizeFp(sum)));
        }
        values.push(row);
      }

      return createArrayValue({ height: m, width: n, values });
    },
  },

  // MDETERM -----------------------------------------------------------------
  {
    id: "mdeterm",
    canonicalName: "MDETERM",
    category: "math",
    localizedNames: { en: ["MDETERM"], fr: ["DETERMAT"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);

      const a = resolveMatrixOfNumbers(args[0], ctx, evaluate);
      if (isError(a)) return a;

      if (a.height !== a.width || a.height === 0) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const det = determinant(a.values);
      if (!Number.isFinite(det)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(normalizeFp(det));
    },
  },

  // MINVERSE ----------------------------------------------------------------
  {
    id: "minverse",
    canonicalName: "MINVERSE",
    category: "array",
    localizedNames: { en: ["MINVERSE"], fr: ["INVERSEMAT"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);

      const a = resolveMatrixOfNumbers(args[0], ctx, evaluate);
      if (isError(a)) return a;

      if (a.height !== a.width || a.height === 0) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const inv = inverse(a.values);
      if (inv === null) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const n = a.height;
      const values: CellValue[][] = [];
      for (let i = 0; i < n; i++) {
        const row: CellValue[] = [];
        for (let j = 0; j < n; j++) {
          const v = inv[i][j];
          if (!Number.isFinite(v)) {
            return new SpreadsheetError(ErrorType.NUM);
          }
          row.push(ctx.numeric.fromNumber(normalizeFp(v)));
        }
        values.push(row);
      }

      return createArrayValue({ height: n, width: n, values });
    },
  },
];
