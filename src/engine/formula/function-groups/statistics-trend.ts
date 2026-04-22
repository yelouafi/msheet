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

// ---------------------------------------------------------------------------
// Numeric helpers
// ---------------------------------------------------------------------------

interface ResolvedMatrix {
  height: number;
  width: number;
  values: CellValue[][];
}

type WrappedCellValue = CellValue | number;

interface CollapsedTimelinePoint {
  time: number;
  value: number;
}

interface EtsCandidateEvaluation {
  level: number;
  trend: number;
  seasonals: number[];
  fitted: number[];
  errors: number[];
  sse: number;
}

interface EtsCandidateParams {
  alpha: number;
  beta: number;
  gamma: number;
}

/**
 * Resolve an AST node into a 2D matrix of CellValue. Accepts ranges, cell
 * refs, array constants, scalars, and any expression producing an
 * array-like value. Scalar inputs are treated as a 1x1 matrix.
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
 * Convert a CellValue matrix to a rectangular number matrix. Blanks, text,
 * and booleans reject with #VALUE!; errors propagate.
 */
function toNumericMatrix(
  matrix: ResolvedMatrix,
  ctx: EvalContext,
): number[][] | SpreadsheetError {
  const out: number[][] = [];
  for (let r = 0; r < matrix.height; r++) {
    const srcRow = matrix.values[r] ?? [];
    const row: number[] = [];
    for (let c = 0; c < matrix.width; c++) {
      const cell = c < srcRow.length ? srcRow[c] ?? null : null;
      if (isError(cell)) return cell;
      if (cell === null || cell === "") {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      if (typeof cell === "string" || typeof cell === "boolean") {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const numeric = coerceScalarToNumeric(cell, ctx.numeric);
      if (isError(numeric)) return numeric;
      const approx = ctx.numeric.toApproxNumber(numeric);
      if (!Number.isFinite(approx)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      row.push(approx);
    }
    out.push(row);
  }
  return out;
}

/** Round away low-order FP noise (matches matrix-algebra normalizeFp). */
function normalizeFp(value: number): number {
  if (!Number.isFinite(value)) return value;
  if (value === 0) return 0;
  return Math.round(value * 1e12) / 1e12;
}

// ---------------------------------------------------------------------------
// Regression core: solve β for XᵀX β = Xᵀ y with Gaussian elimination
// (partial pivoting). Returns null if singular.
// ---------------------------------------------------------------------------

/** Solve the normal equations A β = b where A is symmetric positive
 *  semi-definite. Returns null on singular system. Mutates copies. */
function solveLinearSystem(A: number[][], b: number[]): number[] | null {
  const n = A.length;
  const aug: number[][] = A.map((row, i) => [...row, b[i]]);

  for (let i = 0; i < n; i++) {
    let max = Math.abs(aug[i][i]);
    let pivot = i;
    for (let k = i + 1; k < n; k++) {
      const v = Math.abs(aug[k][i]);
      if (v > max) {
        max = v;
        pivot = k;
      }
    }
    if (max < 1e-14) return null;
    if (pivot !== i) {
      [aug[i], aug[pivot]] = [aug[pivot], aug[i]];
    }
    for (let k = i + 1; k < n; k++) {
      const factor = aug[k][i] / aug[i][i];
      if (factor === 0) continue;
      for (let j = i; j <= n; j++) {
        aug[k][j] -= factor * aug[i][j];
      }
    }
  }

  const x = new Array<number>(n).fill(0);
  for (let i = n - 1; i >= 0; i--) {
    let sum = aug[i][n];
    for (let j = i + 1; j < n; j++) {
      sum -= aug[i][j] * x[j];
    }
    x[i] = sum / aug[i][i];
  }
  return x;
}

/**
 * Flatten a 2D matrix into its "natural" vector orientation. A row vector
 * (height=1) flattens across columns; a column vector (width=1) flattens
 * across rows. 2D matrices are returned as-is for the k-variable case.
 */
function flattenYs(m: number[][]): number[] {
  if (m.length === 1) return [...m[0]];
  const out: number[] = [];
  for (const row of m) out.push(row[0]);
  return out;
}

/**
 * Build the design matrix for known_xs. Each row in the output corresponds
 * to one observation and contains the k independent-variable values for
 * that observation (no intercept column — caller adds that if const=true).
 *
 * The caller passes the raw xs matrix and the number of observations n.
 * Supported orientations:
 *   - xs is 1-D row (1 × n)     → k=1, each observation has one x
 *   - xs is 1-D column (n × 1)  → k=1
 *   - xs is n × k               → k independent vars, rows are observations
 *   - xs is k × n               → k independent vars, cols are observations
 */
function buildDesignFromXs(
  xs: number[][],
  n: number,
): { k: number; rows: number[][] } | SpreadsheetError {
  const h = xs.length;
  const w = xs[0]?.length ?? 0;

  // 1-D vector
  if (h === 1 && w === n) {
    return { k: 1, rows: xs[0].map((v) => [v]) };
  }
  if (w === 1 && h === n) {
    return { k: 1, rows: xs.map((r) => [r[0]]) };
  }

  // 2-D matrix: observations along the same axis as ys.
  // Prefer n × k if height matches n.
  if (h === n) {
    return { k: w, rows: xs.map((r) => [...r]) };
  }
  if (w === n) {
    // k × n: transpose so each row is an observation.
    const rows: number[][] = [];
    for (let j = 0; j < n; j++) {
      const row: number[] = [];
      for (let i = 0; i < h; i++) row.push(xs[i][j]);
      rows.push(row);
    }
    return { k: h, rows };
  }

  return new SpreadsheetError(ErrorType.REF);
}

interface RegressionFit {
  /** Coefficients ordered [intercept, slope_1, slope_2, ..., slope_k].
   *  When const=false intercept is 0 but still included for uniform shape. */
  beta: number[];
  /** Whether the intercept was solved-for (true) or forced to zero (false). */
  hasIntercept: boolean;
  /** Design matrix actually used during fit (with leading 1 col iff hasIntercept). */
  X: number[][];
  /** Observation vector actually used during fit. */
  y: number[];
  /** Number of independent variables (excluding the constant). */
  k: number;
}

function fitLinearRegression(
  ysVec: number[],
  xsRows: number[][],
  k: number,
  useConst: boolean,
): RegressionFit | SpreadsheetError {
  const n = ysVec.length;
  if (n !== xsRows.length || n < 1) {
    return new SpreadsheetError(ErrorType.REF);
  }

  // Build full design matrix: [1, x1, x2, ..., xk] per row (if useConst).
  const X: number[][] = xsRows.map((row) =>
    useConst ? [1, ...row] : [...row],
  );
  const p = X[0]?.length ?? 0; // number of unknowns
  if (p === 0 || n < p) {
    return new SpreadsheetError(ErrorType.REF);
  }

  // Build XᵀX and Xᵀy.
  const XtX: number[][] = Array.from({ length: p }, () =>
    new Array<number>(p).fill(0),
  );
  const Xty: number[] = new Array<number>(p).fill(0);
  for (let i = 0; i < n; i++) {
    const xi = X[i];
    const yi = ysVec[i];
    for (let a = 0; a < p; a++) {
      Xty[a] += xi[a] * yi;
      for (let b = 0; b < p; b++) {
        XtX[a][b] += xi[a] * xi[b];
      }
    }
  }

  const solution = solveLinearSystem(XtX, Xty);
  if (solution === null) {
    return new SpreadsheetError(ErrorType.DIV0);
  }

  const beta = useConst ? solution : [0, ...solution];
  return { beta, hasIntercept: useConst, X, y: ysVec, k };
}

/**
 * Invert a square matrix with Gauss-Jordan. Returns null if singular.
 * Separate from matrix-algebra inverse helper to avoid cross-module churn.
 */
function invertMatrix(M: number[][]): number[][] | null {
  const n = M.length;
  const aug: number[][] = M.map((row, i) => {
    const extended = [...row];
    for (let j = 0; j < n; j++) extended.push(i === j ? 1 : 0);
    return extended;
  });
  for (let i = 0; i < n; i++) {
    let max = Math.abs(aug[i][i]);
    let pivot = i;
    for (let k = i + 1; k < n; k++) {
      const v = Math.abs(aug[k][i]);
      if (v > max) {
        max = v;
        pivot = k;
      }
    }
    if (max < 1e-14) return null;
    if (pivot !== i) {
      [aug[i], aug[pivot]] = [aug[pivot], aug[i]];
    }
    const p = aug[i][i];
    for (let j = 0; j < 2 * n; j++) aug[i][j] /= p;
    for (let k = 0; k < n; k++) {
      if (k === i) continue;
      const factor = aug[k][i];
      if (factor === 0) continue;
      for (let j = 0; j < 2 * n; j++) {
        aug[k][j] -= factor * aug[i][j];
      }
    }
  }
  return aug.map((row) => row.slice(n));
}

interface DiagnosticStats {
  /** Standard errors for each slope (in coefficient-column order, not diagnostic-row order). */
  seSlopes: number[];
  /** Standard error of the intercept (0 if no intercept). */
  seIntercept: number;
  /** Coefficient of determination. */
  r2: number;
  /** Standard error of y estimate. */
  seY: number;
  /** F statistic. */
  F: number;
  /** Degrees of freedom for the residuals (n - p). */
  df: number;
  /** Regression sum of squares. */
  ssReg: number;
  /** Residual sum of squares. */
  ssRes: number;
}

function computeDiagnostics(
  fit: RegressionFit,
): DiagnosticStats | SpreadsheetError {
  const n = fit.y.length;
  const p = fit.X[0]?.length ?? 0;
  const meanY = fit.y.reduce((s, v) => s + v, 0) / n;

  // Predictions and residual sum of squares.
  const yhat: number[] = new Array<number>(n).fill(0);
  for (let i = 0; i < n; i++) {
    let sum = 0;
    const xi = fit.X[i];
    const solvedBeta = fit.hasIntercept ? fit.beta : fit.beta.slice(1);
    for (let j = 0; j < p; j++) sum += xi[j] * solvedBeta[j];
    yhat[i] = sum;
  }
  let ssRes = 0;
  let ssTotal = 0;
  for (let i = 0; i < n; i++) {
    ssRes += (fit.y[i] - yhat[i]) ** 2;
    ssTotal += (fit.y[i] - meanY) ** 2;
  }
  // When const=FALSE Excel reports R² using sum of squared y (not centered).
  if (!fit.hasIntercept) {
    ssTotal = fit.y.reduce((s, v) => s + v * v, 0);
  }
  const ssReg = ssTotal - ssRes;

  const df = n - p;
  const seY = df > 0 ? Math.sqrt(ssRes / df) : 0;
  const r2 = ssTotal === 0 ? (ssRes === 0 ? 1 : 0) : ssReg / ssTotal;

  // (XᵀX)⁻¹ for standard errors.
  const XtX: number[][] = Array.from({ length: p }, () =>
    new Array<number>(p).fill(0),
  );
  for (let i = 0; i < n; i++) {
    const xi = fit.X[i];
    for (let a = 0; a < p; a++) {
      for (let b = 0; b < p; b++) XtX[a][b] += xi[a] * xi[b];
    }
  }
  const inv = invertMatrix(XtX);
  const seCoef: number[] = new Array<number>(p).fill(0);
  if (inv) {
    for (let i = 0; i < p; i++) {
      const v = inv[i][i] * seY * seY;
      seCoef[i] = v >= 0 ? Math.sqrt(v) : 0;
    }
  }

  // F statistic: (ssReg / k) / (ssRes / df)
  // k (independent vars) = p if no intercept else p-1.
  const kVars = fit.hasIntercept ? p - 1 : p;
  const F =
    kVars > 0 && df > 0 && ssRes > 0
      ? (ssReg / kVars) / (ssRes / df)
      : Number.POSITIVE_INFINITY;

  const seSlopes = fit.hasIntercept ? seCoef.slice(1) : seCoef;
  const seIntercept = fit.hasIntercept ? seCoef[0] : 0;

  return {
    seSlopes,
    seIntercept,
    r2,
    seY,
    F,
    df,
    ssReg,
    ssRes,
  };
}

// ---------------------------------------------------------------------------
// Argument resolution helpers
// ---------------------------------------------------------------------------

/** Resolve an optional argument to a boolean flag, defaulting if omitted. */
function resolveBooleanFlag(
  node: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: EvaluateFn,
  defaultValue: boolean,
): boolean | SpreadsheetError {
  if (!node || node.type === "omitted") return defaultValue;
  const v = evaluate(node, ctx);
  if (isError(v)) return v;
  if (v === null || v === "") return defaultValue;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (typeof v === "string") {
    const upper = v.toUpperCase();
    if (upper === "TRUE") return true;
    if (upper === "FALSE") return false;
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (isArrayLikeValue(v)) {
    const cell = v.values[0]?.[0] ?? null;
    if (typeof cell === "boolean") return cell;
    if (typeof cell === "number") return cell !== 0;
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

/**
 * Resolve known_xs. If the argument is omitted, defaults to {1,2,...,n} as
 * a column vector aligned with n observations.
 */
function resolveKnownXs(
  node: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: EvaluateFn,
  n: number,
): number[][] | SpreadsheetError {
  if (!node || node.type === "omitted") {
    const rows: number[][] = [];
    for (let i = 1; i <= n; i++) rows.push([i]);
    return rows;
  }
  const m = resolveMatrix(node, ctx, evaluate);
  if (isError(m)) return m;
  return toNumericMatrix(m, ctx);
}

// ---------------------------------------------------------------------------
// Output builders
// ---------------------------------------------------------------------------

/**
 * Build the coefficients row for a LINEST-style 1 × (k+1) output. Excel
 * orders it as [m_k, m_{k-1}, ..., m_1, b]. beta is stored as
 * [b, m_1, ..., m_k] internally.
 */
function coefficientsRow(beta: number[]): number[] {
  const b = beta[0];
  const slopes = beta.slice(1); // m_1 .. m_k
  const reversedSlopes = [...slopes].reverse(); // m_k .. m_1
  return [...reversedSlopes, b];
}

function finalizeNumber(value: number): WrappedCellValue | SpreadsheetError {
  if (!Number.isFinite(value)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return normalizeFp(value);
}

function wrapArray(
  values: WrappedCellValue[][],
  ctx: EvalContext,
): FormulaResult {
  const h = values.length;
  const w = values[0]?.length ?? 0;
  // Normalize any raw numbers into the numeric backend.
  const wrapped: CellValue[][] = values.map((row) =>
    row.map((cell) => {
      if (typeof cell === "number") return ctx.numeric.fromNumber(cell);
      return cell;
    }),
  );
  return createArrayValue({ height: h, width: w, values: wrapped });
}

// ---------------------------------------------------------------------------
// LINEST / LOGEST implementation core
// ---------------------------------------------------------------------------

/**
 * Core regression evaluation used by LINEST (and LOGEST after log
 * transform of y). Returns a regression fit plus diagnostics on demand.
 */
function runLinestCore(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
  transformY: (y: number) => number | SpreadsheetError,
  inverseY: (v: number) => number,
): FormulaResult {
  if (args.length < 1 || args.length > 4) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const ysMatrix = resolveMatrix(args[0], ctx, evaluate);
  if (isError(ysMatrix)) return ysMatrix;
  const ysNumeric = toNumericMatrix(ysMatrix, ctx);
  if (isError(ysNumeric)) return ysNumeric;
  const ysFlat = flattenYs(ysNumeric);
  if (ysFlat.length < 2) {
    return new SpreadsheetError(ErrorType.REF);
  }

  // Apply y transform (identity for LINEST, ln for LOGEST).
  const ysTransformed: number[] = [];
  for (const y of ysFlat) {
    const t = transformY(y);
    if (isError(t)) return t;
    ysTransformed.push(t);
  }

  const n = ysFlat.length;

  // Resolve known_xs (default to 1..n column vector).
  const xsNumeric = resolveKnownXs(args[1], ctx, evaluate, n);
  if (isError(xsNumeric)) return xsNumeric;

  const design = buildDesignFromXs(xsNumeric, n);
  if (isError(design)) return design;

  // const flag
  const useConst = resolveBooleanFlag(args[2], ctx, evaluate, true);
  if (isError(useConst)) return useConst;

  // stats flag
  const wantStats = resolveBooleanFlag(args[3], ctx, evaluate, false);
  if (isError(wantStats)) return wantStats;

  const fit = fitLinearRegression(
    ysTransformed,
    design.rows,
    design.k,
    useConst,
  );
  if (isError(fit)) return fit;

  const k = design.k;
  // Coefficients row (linear space).
  const linearRow = coefficientsRow(fit.beta); // [m_k, ..., m_1, b] in linear

  // Transform back to output space for LOGEST: slopes exponentiate, intercept exponentiates.
  const displayRow: number[] = linearRow.map((v) => inverseY(v));

  const naCell = new SpreadsheetError(ErrorType.NA);
  const width = k + 1;

  if (!wantStats) {
    const row: WrappedCellValue[] = [];
    for (const v of displayRow) {
      const f = finalizeNumber(v);
      row.push(f);
    }
    return wrapArray([row], ctx);
  }

  // stats=TRUE: 5 × (k+1) diagnostics.
  const diag = computeDiagnostics(fit);
  if (isError(diag)) return diag;

  // Row 1: standard errors in the same order as coefficients (m_k, ..., m_1, b).
  // For LOGEST Excel reports SE of the linear (log-space) coefficients —
  // this is the Excel behavior; we follow suit.
  const seSlopesReversed = [...diag.seSlopes].reverse();
  const seRow: WrappedCellValue[] = [];
  for (const se of seSlopesReversed) {
    seRow.push(finalizeNumber(se));
  }
  seRow.push(finalizeNumber(diag.seIntercept));

  // Row 2: [r², seY, #N/A, ...]
  const row2: WrappedCellValue[] = [
    finalizeNumber(diag.r2),
    finalizeNumber(diag.seY),
  ];
  while (row2.length < width) row2.push(naCell);

  // Row 3: [F, df, #N/A, ...]
  const fCell = Number.isFinite(diag.F)
    ? finalizeNumber(diag.F)
    : new SpreadsheetError(ErrorType.NUM);
  const row3: WrappedCellValue[] = [fCell, finalizeNumber(diag.df)];
  while (row3.length < width) row3.push(naCell);

  // Row 4: [ssReg, ssRes, #N/A, ...]
  const row4: WrappedCellValue[] = [
    finalizeNumber(diag.ssReg),
    finalizeNumber(diag.ssRes),
  ];
  while (row4.length < width) row4.push(naCell);

  const coefRow: WrappedCellValue[] = displayRow.map((v) => finalizeNumber(v));

  return wrapArray([coefRow, seRow, row2, row3, row4], ctx);
}

// ---------------------------------------------------------------------------
// TREND / GROWTH implementation core
// ---------------------------------------------------------------------------

function runTrendCore(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
  transformY: (y: number) => number | SpreadsheetError,
  inverseY: (v: number) => number,
): FormulaResult {
  if (args.length < 1 || args.length > 4) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const ysMatrix = resolveMatrix(args[0], ctx, evaluate);
  if (isError(ysMatrix)) return ysMatrix;
  const ysNumeric = toNumericMatrix(ysMatrix, ctx);
  if (isError(ysNumeric)) return ysNumeric;
  const ysFlat = flattenYs(ysNumeric);
  if (ysFlat.length < 2) {
    return new SpreadsheetError(ErrorType.REF);
  }

  const ysTransformed: number[] = [];
  for (const y of ysFlat) {
    const t = transformY(y);
    if (isError(t)) return t;
    ysTransformed.push(t);
  }

  const n = ysFlat.length;

  const xsNumeric = resolveKnownXs(args[1], ctx, evaluate, n);
  if (isError(xsNumeric)) return xsNumeric;

  const design = buildDesignFromXs(xsNumeric, n);
  if (isError(design)) return design;

  const useConst = resolveBooleanFlag(args[3], ctx, evaluate, true);
  if (isError(useConst)) return useConst;

  const fit = fitLinearRegression(
    ysTransformed,
    design.rows,
    design.k,
    useConst,
  );
  if (isError(fit)) return fit;

  // Resolve new_xs. If omitted, predict at the training points.
  let newXsMatrix: { height: number; width: number; rows: number[][] };
  if (!args[2] || args[2].type === "omitted") {
    newXsMatrix = {
      height: design.rows.length,
      width: design.k === 1 ? 1 : design.k,
      rows: design.rows,
    };
  } else {
    const rawMatrix = resolveMatrix(args[2], ctx, evaluate);
    if (isError(rawMatrix)) return rawMatrix;
    const numericMatrix = toNumericMatrix(rawMatrix, ctx);
    if (isError(numericMatrix)) return numericMatrix;
    const h = numericMatrix.length;
    const w = numericMatrix[0]?.length ?? 0;

    if (design.k === 1) {
      // Each cell is one x. Output shape mirrors new_xs shape exactly.
      const rows: number[][] = [];
      for (let r = 0; r < h; r++) {
        for (let c = 0; c < w; c++) {
          rows.push([numericMatrix[r][c]]);
        }
      }
      newXsMatrix = { height: h, width: w, rows };
    } else {
      // Multi-variable: one observation per row (h × k) is the expected orientation.
      if (w === design.k) {
        newXsMatrix = {
          height: h,
          width: 1,
          rows: numericMatrix.map((r) => [...r]),
        };
      } else if (h === design.k) {
        // k × m → transpose so each new observation is a row.
        const rows: number[][] = [];
        for (let j = 0; j < w; j++) {
          const row: number[] = [];
          for (let i = 0; i < h; i++) row.push(numericMatrix[i][j]);
          rows.push(row);
        }
        newXsMatrix = { height: w, width: 1, rows };
      } else {
        return new SpreadsheetError(ErrorType.REF);
      }
    }
  }

  // Project each new_x observation through the fit and invert the y transform.
  const solvedBeta = fit.hasIntercept ? fit.beta : fit.beta.slice(1);
  const predictions: number[] = newXsMatrix.rows.map((row) => {
    const xVec = fit.hasIntercept ? [1, ...row] : [...row];
    let sum = 0;
    for (let i = 0; i < xVec.length; i++) sum += xVec[i] * solvedBeta[i];
    return inverseY(sum);
  });

  const outH = newXsMatrix.height;
  const outW = newXsMatrix.width;
  const values: WrappedCellValue[][] = [];
  let idx = 0;
  for (let r = 0; r < outH; r++) {
    const row: WrappedCellValue[] = [];
    for (let c = 0; c < outW; c++) {
      row.push(finalizeNumber(predictions[idx++]));
    }
    values.push(row);
  }
  return wrapArray(values, ctx);
}

// ---------------------------------------------------------------------------
// FORECAST helpers
// ---------------------------------------------------------------------------

function runForecast(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  if (args.length !== 3) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  // x — must be numeric scalar.
  const xValue = evaluate(args[0], ctx);
  if (isError(xValue)) return xValue;
  let xScalar: CellValue;
  if (isArrayLikeValue(xValue)) {
    xScalar = xValue.values[0]?.[0] ?? null;
  } else {
    xScalar = xValue as CellValue;
  }
  if (xScalar === null || xScalar === "") {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (typeof xScalar === "string" || typeof xScalar === "boolean") {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (isError(xScalar)) return xScalar;
  const xNumeric = coerceScalarToNumeric(xScalar, ctx.numeric);
  if (isError(xNumeric)) return xNumeric;
  const x = ctx.numeric.toApproxNumber(xNumeric);

  const ysMatrix = resolveMatrix(args[1], ctx, evaluate);
  if (isError(ysMatrix)) return ysMatrix;
  const xsMatrix = resolveMatrix(args[2], ctx, evaluate);
  if (isError(xsMatrix)) return xsMatrix;
  const ysNumeric = toNumericMatrix(ysMatrix, ctx);
  if (isError(ysNumeric)) return ysNumeric;
  const xsNumeric = toNumericMatrix(xsMatrix, ctx);
  if (isError(xsNumeric)) return xsNumeric;

  const ys = flattenYs(ysNumeric);
  const xs = flattenYs(xsNumeric);
  if (ys.length !== xs.length) {
    return new SpreadsheetError(ErrorType.NA);
  }
  if (ys.length < 2) {
    return new SpreadsheetError(ErrorType.DIV0);
  }

  const n = ys.length;
  const mx = xs.reduce((s, v) => s + v, 0) / n;
  const my = ys.reduce((s, v) => s + v, 0) / n;
  let num = 0;
  let den = 0;
  for (let i = 0; i < n; i++) {
    const dx = xs[i] - mx;
    num += dx * (ys[i] - my);
    den += dx * dx;
  }
  if (den === 0) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  const slope = num / den;
  const intercept = my - slope * mx;
  const prediction = intercept + slope * x;
  return ctx.numeric.fromNumber(normalizeFp(prediction));
}

// ---------------------------------------------------------------------------
// FORECAST.ETS family helpers
// ---------------------------------------------------------------------------

interface EtsPreparedSeries {
  values: number[];
  step: number;
  lastTime: number;
}

interface EtsModelMetrics {
  alpha: number;
  beta: number;
  gamma: number;
  mase: number;
  smape: number;
  mae: number;
  rmse: number;
}

interface EtsModel {
  level: number;
  trend: number;
  seasonals: number[];
  period: number;
  metrics: EtsModelMetrics;
}

function medianOfNumbers(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 === 1
    ? sorted[mid]
    : (sorted[mid - 1] + sorted[mid]) / 2;
}

function vectorFromMatrix(matrix: number[][]): number[] | SpreadsheetError {
  const height = matrix.length;
  const width = matrix[0]?.length ?? 0;
  if (height === 0 || width === 0) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (height === 1) return [...matrix[0]];
  if (width === 1) return matrix.map((row) => row[0]);
  return new SpreadsheetError(ErrorType.VALUE);
}

function resolveVectorArgument(
  node: ASTNode,
  ctx: EvalContext,
  evaluate: EvaluateFn,
): number[] | SpreadsheetError {
  const matrix = resolveMatrix(node, ctx, evaluate);
  if (isError(matrix)) return matrix;
  const numeric = toNumericMatrix(matrix, ctx);
  if (isError(numeric)) return numeric;
  return vectorFromMatrix(numeric);
}

function resolveScalarApproxNumber(
  node: ASTNode,
  ctx: EvalContext,
  evaluate: EvaluateFn,
): number | SpreadsheetError {
  const value = evaluate(node, ctx);
  if (isError(value)) return value;
  let scalar: CellValue;
  if (isArrayLikeValue(value)) {
    scalar = value.values[0]?.[0] ?? null;
  } else {
    scalar = value as CellValue;
  }
  if (scalar === null || scalar === "") {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (typeof scalar === "string" || typeof scalar === "boolean") {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (isError(scalar)) return scalar;
  const numeric = coerceScalarToNumeric(scalar, ctx.numeric);
  if (isError(numeric)) return numeric;
  const approx = ctx.numeric.toApproxNumber(numeric);
  if (!Number.isFinite(approx)) return new SpreadsheetError(ErrorType.NUM);
  return approx;
}

function resolveOptionalWholeNumber(
  node: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: EvaluateFn,
  defaultValue: number,
): number | SpreadsheetError {
  if (!node || node.type === "omitted") return defaultValue;
  const value = resolveScalarApproxNumber(node, ctx, evaluate);
  if (isError(value)) return value;
  const rounded = Math.round(value);
  if (Math.abs(value - rounded) > 1e-9) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return rounded;
}

function resolveOptionalApproxNumber(
  node: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: EvaluateFn,
  defaultValue: number,
): number | SpreadsheetError {
  if (!node || node.type === "omitted") return defaultValue;
  return resolveScalarApproxNumber(node, ctx, evaluate);
}

function aggregateDuplicateTimelineValues(
  values: number[],
  aggregation: number,
): number | SpreadsheetError {
  switch (aggregation) {
    case 0:
      return values.reduce((sum, value) => sum + value, 0) / values.length;
    case 1:
      return values.reduce((sum, value) => sum + value, 0);
    case 2:
    case 3:
      return values.length;
    case 4:
      return Math.min(...values);
    case 5:
      return Math.max(...values);
    case 6:
      return medianOfNumbers(values);
    default:
      return new SpreadsheetError(ErrorType.NUM);
  }
}

function prepareEtsSeries(
  rawValues: number[],
  rawTimeline: number[],
  dataCompletion: number,
  aggregation: number,
): EtsPreparedSeries | SpreadsheetError {
  if (rawValues.length !== rawTimeline.length) {
    return new SpreadsheetError(ErrorType.NA);
  }
  if (rawValues.length < 2) return new SpreadsheetError(ErrorType.NUM);
  if (dataCompletion !== 0 && dataCompletion !== 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (aggregation < 0 || aggregation > 6) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const grouped = new Map<number, number[]>();
  for (let index = 0; index < rawTimeline.length; index++) {
    const time = rawTimeline[index];
    const existing = grouped.get(time);
    if (existing) {
      existing.push(rawValues[index]);
    } else {
      grouped.set(time, [rawValues[index]]);
    }
  }

  const collapsed: Array<CollapsedTimelinePoint | SpreadsheetError> = [...grouped.entries()]
    .sort((left, right) => left[0] - right[0])
    .map(([time, duplicateValues]) => {
      const aggregated = aggregateDuplicateTimelineValues(duplicateValues, aggregation);
      return isError(aggregated)
        ? aggregated
        : { time, value: aggregated };
    });
  const collapsedError = collapsed.find(
    (entry): entry is SpreadsheetError => isError(entry),
  );
  if (collapsedError) return collapsedError;
  const timelinePoints = collapsed as CollapsedTimelinePoint[];

  if (timelinePoints.length < 2) return new SpreadsheetError(ErrorType.NUM);

  const step = timelinePoints[1].time - timelinePoints[0].time;
  const stepTolerance = Math.max(1e-9, Math.abs(step) * 1e-9);
  if (!(step > 0)) return new SpreadsheetError(ErrorType.NUM);

  for (let index = 2; index < timelinePoints.length; index++) {
    const diff = timelinePoints[index].time - timelinePoints[index - 1].time;
    if (Math.abs(diff - step) > stepTolerance) {
      return new SpreadsheetError(ErrorType.NUM);
    }
  }

  const start = timelinePoints[0].time;
  const end = timelinePoints[timelinePoints.length - 1].time;
  const slotCount = Math.round((end - start) / step) + 1;
  if (slotCount < timelinePoints.length) return new SpreadsheetError(ErrorType.NUM);

  const valuesBySlot = new Array<number | null>(slotCount).fill(null);
  for (const point of timelinePoints) {
    const slot = Math.round((point.time - start) / step);
    const reconstructed = start + (slot * step);
    if (Math.abs(reconstructed - point.time) > stepTolerance) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    valuesBySlot[slot] = point.value;
  }

  const missingCount = valuesBySlot.reduce<number>(
    (count, value) => count + (value === null ? 1 : 0),
    0,
  );
  if (missingCount / slotCount > 0.3) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const filledValues = [...valuesBySlot];
  for (let index = 0; index < filledValues.length; index++) {
    if (filledValues[index] !== null) continue;
    if (dataCompletion === 0) {
      filledValues[index] = 0;
      continue;
    }

    let previous = index - 1;
    while (previous >= 0 && filledValues[previous] === null) previous -= 1;
    let next = index + 1;
    while (next < filledValues.length && filledValues[next] === null) next += 1;

    const previousValue = previous >= 0 ? filledValues[previous] : null;
    const nextValue = next < filledValues.length ? filledValues[next] : null;
    filledValues[index] = previousValue !== null && nextValue !== null
      ? (previousValue + nextValue) / 2
      : previousValue ?? nextValue ?? 0;
  }

  return {
    values: filledValues.map((value) => value ?? 0),
    step,
    lastTime: end,
  };
}

function detectSeasonalityPeriod(values: number[]): number {
  const n = values.length;
  if (n < 6) return 0;
  const mean = values.reduce((sum, value) => sum + value, 0) / n;
  let totalSs = 0;
  for (const value of values) totalSs += (value - mean) ** 2;
  if (totalSs === 0) return 0;

  const maxCandidate = Math.min(Math.floor(n / 2), 24, 8760);
  let bestPeriod = 0;
  let bestScore = 0;

  for (let period = 2; period <= maxCandidate; period++) {
    const groups = Array.from({ length: period }, () => [] as number[]);
    for (let index = 0; index < n; index++) {
      groups[index % period].push(values[index]);
    }
    if (groups.some((group) => group.length < 2)) continue;

    let withinSs = 0;
    for (const group of groups) {
      const groupMean = group.reduce((sum, value) => sum + value, 0) / group.length;
      for (const value of group) {
        withinSs += (value - groupMean) ** 2;
      }
    }

    const strength = Math.max(0, 1 - (withinSs / totalSs));
    const penalizedScore = strength * (1 - (period / n));
    if (penalizedScore > bestScore + 1e-12) {
      bestScore = penalizedScore;
      bestPeriod = period;
    }
  }

  return bestScore >= 0.1 ? bestPeriod : 0;
}

function resolveSeasonalityPeriod(
  requested: number,
  values: number[],
): number | SpreadsheetError {
  if (requested < 0 || requested > 8760) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (requested === 0) return 0;
  if (requested === 1) return detectSeasonalityPeriod(values);
  if (requested * 2 > values.length) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return requested;
}

function initializeSeasonalState(
  values: number[],
  period: number,
): { level: number; trend: number; seasonals: number[] } {
  const seasons = Math.floor(values.length / period);
  const seasonAverages: number[] = [];
  for (let season = 0; season < seasons; season++) {
    const start = season * period;
    const slice = values.slice(start, start + period);
    seasonAverages.push(slice.reduce((sum, value) => sum + value, 0) / period);
  }

  const seasonals: number[] = [];
  for (let offset = 0; offset < period; offset++) {
    const offsets: number[] = [];
    for (let season = 0; season < seasons; season++) {
      const index = (season * period) + offset;
      if (index >= values.length) break;
      offsets.push(values[index] - seasonAverages[season]);
    }
    seasonals.push(offsets.reduce((sum, value) => sum + value, 0) / offsets.length);
  }

  const level = seasonAverages[0];
  let trend = 0;
  if (seasonAverages.length > 1) {
    let totalTrend = 0;
    for (let season = 0; season < seasonAverages.length - 1; season++) {
      totalTrend += (seasonAverages[season + 1] - seasonAverages[season]) / period;
    }
    trend = totalTrend / (seasonAverages.length - 1);
  }

  return { level, trend, seasonals };
}

function evaluateEtsCandidate(
  values: number[],
  period: number,
  alpha: number,
  beta: number,
  gamma: number,
): EtsCandidateEvaluation | SpreadsheetError {
  if (alpha < 0 || alpha > 1 || beta < 0 || beta > 1 || gamma < 0 || gamma > 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  if (period === 0) {
    let level = values[0];
    let trend = (values[values.length - 1] - values[0]) / Math.max(1, values.length - 1);
    const fitted: number[] = [];
    const errors: number[] = [];

    for (let index = 1; index < values.length; index++) {
      const forecast = level + trend;
      const error = values[index] - forecast;
      fitted.push(forecast);
      errors.push(error);
      level = level + trend + (alpha * error);
      trend = trend + (beta * error);
    }

    const sse = errors.reduce((sum, error) => sum + (error * error), 0);
    return { level, trend, seasonals: [], fitted, errors, sse };
  }

  if (values.length < period * 2) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  let { level, trend, seasonals } = initializeSeasonalState(values, period);
  seasonals = [...seasonals];
  const fitted: number[] = [];
  const errors: number[] = [];

  for (let index = period; index < values.length; index++) {
    const seasonIndex = index % period;
    const forecast = level + trend + seasonals[seasonIndex];
    const error = values[index] - forecast;
    fitted.push(forecast);
    errors.push(error);
    level = level + trend + (alpha * error);
    trend = trend + (beta * error);
    seasonals[seasonIndex] = seasonals[seasonIndex] + (gamma * error);
  }

  const sse = errors.reduce((sum, error) => sum + (error * error), 0);
  return { level, trend, seasonals, fitted, errors, sse };
}

function optimizeEtsModel(
  values: number[],
  period: number,
): EtsModel | SpreadsheetError {
  const alphaCandidates = [0, 0.2, 0.4, 0.6, 0.8, 1];
  const trendCandidates = [0, 0.1, 0.2, 0.4, 0.6, 0.8, 1];
  const seasonCandidates = period === 0
    ? [0]
    : [0, 0.1, 0.2, 0.4, 0.6, 0.8, 1];

  let bestParams: EtsCandidateParams | null = null;
  let bestEval: EtsCandidateEvaluation | null = null;

  for (const alpha of alphaCandidates) {
    for (const beta of trendCandidates) {
      for (const gamma of seasonCandidates) {
        const candidate = evaluateEtsCandidate(values, period, alpha, beta, gamma);
        if (isError(candidate)) return candidate;
        if (!bestEval || candidate.sse < bestEval.sse) {
          bestEval = candidate;
          bestParams = { alpha, beta, gamma };
        }
      }
    }
  }

  if (!bestEval || !bestParams) return new SpreadsheetError(ErrorType.NUM);

  const refinementSteps = [0.1, 0.05, 0.02, 0.01, 0.005];
  for (const step of refinementSteps) {
    let improved = true;
    while (improved) {
      improved = false;
      const alphaOptions: number[] = Array.from(new Set([
        Math.max(0, Math.min(1, bestParams.alpha - step)),
        bestParams.alpha,
        Math.max(0, Math.min(1, bestParams.alpha + step)),
      ]));
      const betaOptions: number[] = Array.from(new Set([
        Math.max(0, Math.min(1, bestParams.beta - step)),
        bestParams.beta,
        Math.max(0, Math.min(1, bestParams.beta + step)),
      ]));
      const gammaOptions: number[] = period === 0
        ? [0]
        : Array.from(new Set([
          Math.max(0, Math.min(1, bestParams.gamma - step)),
          bestParams.gamma,
          Math.max(0, Math.min(1, bestParams.gamma + step)),
        ]));

      for (const alpha of alphaOptions) {
        for (const beta of betaOptions) {
          for (const gamma of gammaOptions) {
            const candidate = evaluateEtsCandidate(values, period, alpha, beta, gamma);
            if (isError(candidate)) return candidate;
            if (candidate.sse + 1e-9 < bestEval.sse) {
              bestEval = candidate;
              bestParams = { alpha, beta, gamma };
              improved = true;
            }
          }
        }
      }
    }
  }

  const warmup = period === 0 ? 1 : period;
  const actual = values.slice(warmup);
  const errors = bestEval.errors;
  const mae = errors.length === 0
    ? 0
    : errors.reduce((sum, error) => sum + Math.abs(error), 0) / errors.length;
  const rmse = errors.length === 0
    ? 0
    : Math.sqrt(bestEval.sse / errors.length);
  const smape = errors.length === 0
    ? 0
    : actual.reduce((sum, value, index) => {
      const fitted = bestEval.fitted[index];
      const denom = Math.abs(value) + Math.abs(fitted);
      if (denom === 0) return sum;
      return sum + ((2 * Math.abs(value - fitted)) / denom);
    }, 0) / errors.length;

  const scaleErrors: number[] = [];
  if (period > 0) {
    for (let index = period; index < values.length; index++) {
      scaleErrors.push(Math.abs(values[index] - values[index - period]));
    }
  } else {
    for (let index = 1; index < values.length; index++) {
      scaleErrors.push(Math.abs(values[index] - values[index - 1]));
    }
  }
  const scale = scaleErrors.length === 0
    ? 0
    : scaleErrors.reduce((sum, value) => sum + value, 0) / scaleErrors.length;
  const mase = scale === 0
    ? (mae === 0 ? 0 : Number.POSITIVE_INFINITY)
    : mae / scale;

  return {
    level: bestEval.level,
    trend: bestEval.trend,
    seasonals: bestEval.seasonals,
    period,
    metrics: {
      alpha: bestParams.alpha,
      beta: bestParams.beta,
      gamma: period === 0 ? 0 : bestParams.gamma,
      mase,
      smape,
      mae,
      rmse,
    },
  };
}

function forecastFromEtsModel(
  model: EtsModel,
  seriesLength: number,
  horizon: number,
): number {
  if (model.period === 0) {
    return model.level + (horizon * model.trend);
  }
  const seasonIndex = (seriesLength + horizon - 1) % model.period;
  return model.level + (horizon * model.trend) + model.seasonals[seasonIndex];
}

function resolveForecastHorizon(
  target: number,
  lastTime: number,
  step: number,
): number | SpreadsheetError {
  const rawHorizon = (target - lastTime) / step;
  if (!Number.isFinite(rawHorizon) || rawHorizon <= 0) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const rounded = Math.round(rawHorizon);
  const tolerance = Math.max(1e-9, Math.abs(rawHorizon) * 1e-9);
  if (Math.abs(rawHorizon - rounded) > tolerance) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return rounded;
}

// Peter Acklam's inverse normal approximation, copied locally so
// FORECAST.ETS.CONFINT can stay self-contained within the trend group.
function inverseStandardNormal(probability: number): number | SpreadsheetError {
  if (!(probability > 0 && probability < 1) || !Number.isFinite(probability)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const a1 = -3.969683028665376e+01;
  const a2 =  2.209460984245205e+02;
  const a3 = -2.759285104469687e+02;
  const a4 =  1.383577518672690e+02;
  const a5 = -3.066479806614716e+01;
  const a6 =  2.506628277459239e+00;
  const b1 = -5.447609879822406e+01;
  const b2 =  1.615858368580409e+02;
  const b3 = -1.556989798598866e+02;
  const b4 =  6.680131188771972e+01;
  const b5 = -1.328068155288572e+01;
  const c1 = -7.784894002430293e-03;
  const c2 = -3.223964580411365e-01;
  const c3 = -2.400758277161838e+00;
  const c4 = -2.549732539343734e+00;
  const c5 =  4.374664141464968e+00;
  const c6 =  2.938163982698783e+00;
  const d1 =  7.784695709041462e-03;
  const d2 =  3.224671290700398e-01;
  const d3 =  2.445134137142996e+00;
  const d4 =  3.754408661907416e+00;

  const pLow = 0.02425;
  const pHigh = 1 - pLow;

  if (probability < pLow) {
    const q = Math.sqrt(-2 * Math.log(probability));
    return (((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6)
      / ((((d1 * q + d2) * q + d3) * q + d4) * q + 1);
  }
  if (probability <= pHigh) {
    const q = probability - 0.5;
    const r = q * q;
    return (((((a1 * r + a2) * r + a3) * r + a4) * r + a5) * r + a6) * q
      / (((((b1 * r + b2) * r + b3) * r + b4) * r + b5) * r + 1);
  }

  const q = Math.sqrt(-2 * Math.log(1 - probability));
  return -(((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6)
    / ((((d1 * q + d2) * q + d3) * q + d4) * q + 1);
}

function runForecastEts(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  if (args.length < 3 || args.length > 6) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const target = resolveScalarApproxNumber(args[0], ctx, evaluate);
  if (isError(target)) return target;
  const values = resolveVectorArgument(args[1], ctx, evaluate);
  if (isError(values)) return values;
  const timeline = resolveVectorArgument(args[2], ctx, evaluate);
  if (isError(timeline)) return timeline;

  const requestedSeasonality = resolveOptionalWholeNumber(args[3], ctx, evaluate, 1);
  if (isError(requestedSeasonality)) return requestedSeasonality;
  const dataCompletion = resolveOptionalWholeNumber(args[4], ctx, evaluate, 1);
  if (isError(dataCompletion)) return dataCompletion;
  const aggregation = resolveOptionalWholeNumber(args[5], ctx, evaluate, 0);
  if (isError(aggregation)) return aggregation;

  const prepared = prepareEtsSeries(values, timeline, dataCompletion, aggregation);
  if (isError(prepared)) return prepared;
  const period = resolveSeasonalityPeriod(requestedSeasonality, prepared.values);
  if (isError(period)) return period;
  const horizon = resolveForecastHorizon(target, prepared.lastTime, prepared.step);
  if (isError(horizon)) return horizon;
  const model = optimizeEtsModel(prepared.values, period);
  if (isError(model)) return model;
  return ctx.numeric.fromNumber(
    normalizeFp(forecastFromEtsModel(model, prepared.values.length, horizon)),
  );
}

function runForecastEtsConfint(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  if (args.length < 3 || args.length > 7) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const target = resolveScalarApproxNumber(args[0], ctx, evaluate);
  if (isError(target)) return target;
  const values = resolveVectorArgument(args[1], ctx, evaluate);
  if (isError(values)) return values;
  const timeline = resolveVectorArgument(args[2], ctx, evaluate);
  if (isError(timeline)) return timeline;

  const confidence = resolveOptionalApproxNumber(args[3], ctx, evaluate, 0.95);
  if (isError(confidence)) return confidence;
  if (!(confidence > 0 && confidence < 1)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const requestedSeasonality = resolveOptionalWholeNumber(args[4], ctx, evaluate, 1);
  if (isError(requestedSeasonality)) return requestedSeasonality;
  const dataCompletion = resolveOptionalWholeNumber(args[5], ctx, evaluate, 1);
  if (isError(dataCompletion)) return dataCompletion;
  const aggregation = resolveOptionalWholeNumber(args[6], ctx, evaluate, 0);
  if (isError(aggregation)) return aggregation;

  const prepared = prepareEtsSeries(values, timeline, dataCompletion, aggregation);
  if (isError(prepared)) return prepared;
  const period = resolveSeasonalityPeriod(requestedSeasonality, prepared.values);
  if (isError(period)) return period;
  const horizon = resolveForecastHorizon(target, prepared.lastTime, prepared.step);
  if (isError(horizon)) return horizon;
  const model = optimizeEtsModel(prepared.values, period);
  if (isError(model)) return model;

  const z = inverseStandardNormal(0.5 + (confidence / 2));
  if (isError(z)) return z;
  const radius = z * model.metrics.rmse * Math.sqrt(horizon);
  return ctx.numeric.fromNumber(normalizeFp(radius));
}

function runForecastEtsSeasonality(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  if (args.length < 2 || args.length > 4) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const values = resolveVectorArgument(args[0], ctx, evaluate);
  if (isError(values)) return values;
  const timeline = resolveVectorArgument(args[1], ctx, evaluate);
  if (isError(timeline)) return timeline;
  const dataCompletion = resolveOptionalWholeNumber(args[2], ctx, evaluate, 1);
  if (isError(dataCompletion)) return dataCompletion;
  const aggregation = resolveOptionalWholeNumber(args[3], ctx, evaluate, 0);
  if (isError(aggregation)) return aggregation;

  const prepared = prepareEtsSeries(values, timeline, dataCompletion, aggregation);
  if (isError(prepared)) return prepared;
  const period = detectSeasonalityPeriod(prepared.values);
  return ctx.numeric.fromNumber(period);
}

function runForecastEtsStat(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  if (args.length < 3 || args.length > 6) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const values = resolveVectorArgument(args[0], ctx, evaluate);
  if (isError(values)) return values;
  const timeline = resolveVectorArgument(args[1], ctx, evaluate);
  if (isError(timeline)) return timeline;
  const statisticType = resolveOptionalWholeNumber(args[2], ctx, evaluate, 0);
  if (isError(statisticType)) return statisticType;
  if (statisticType < 1 || statisticType > 8) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const requestedSeasonality = resolveOptionalWholeNumber(args[3], ctx, evaluate, 1);
  if (isError(requestedSeasonality)) return requestedSeasonality;
  const dataCompletion = resolveOptionalWholeNumber(args[4], ctx, evaluate, 1);
  if (isError(dataCompletion)) return dataCompletion;
  const aggregation = resolveOptionalWholeNumber(args[5], ctx, evaluate, 0);
  if (isError(aggregation)) return aggregation;

  const prepared = prepareEtsSeries(values, timeline, dataCompletion, aggregation);
  if (isError(prepared)) return prepared;
  const period = resolveSeasonalityPeriod(requestedSeasonality, prepared.values);
  if (isError(period)) return period;
  const model = optimizeEtsModel(prepared.values, period);
  if (isError(model)) return model;

  let output: number;
  switch (statisticType) {
    case 1:
      output = model.metrics.alpha;
      break;
    case 2:
      output = model.metrics.beta;
      break;
    case 3:
      output = model.metrics.gamma;
      break;
    case 4:
      output = model.metrics.mase;
      break;
    case 5:
      output = model.metrics.smape;
      break;
    case 6:
      output = model.metrics.mae;
      break;
    case 7:
      output = model.metrics.rmse;
      break;
    case 8:
      output = prepared.step;
      break;
    default:
      return new SpreadsheetError(ErrorType.NUM);
  }

  if (!Number.isFinite(output)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return ctx.numeric.fromNumber(normalizeFp(output));
}

// ---------------------------------------------------------------------------
// FUNCTION DEFINITIONS
// ---------------------------------------------------------------------------

const identityTransform = (y: number) => y;
const identityInverse = (v: number) => v;

const logTransform = (y: number): number | SpreadsheetError => {
  if (!(y > 0)) return new SpreadsheetError(ErrorType.NUM);
  return Math.log(y);
};
const expInverse = (v: number) => Math.exp(v);

export const STATISTICS_TREND_FUNCTIONS: FormulaFunctionDefinition[] = [
  // FORECAST / FORECAST.LINEAR ----------------------------------------------
  {
    id: "forecast",
    canonicalName: "FORECAST",
    aliases: ["FORECAST.LINEAR"],
    category: "statistics",
    localizedNames: {
      en: ["FORECAST", "FORECAST.LINEAR"],
      fr: ["FORECAST", "FORECAST.LINEAR", "PREVISION", "PREVISION.LINEAIRE"],
    },
    impl(args, ctx, evaluate) {
      return runForecast(args, ctx, evaluate);
    },
  },

  // FORECAST.ETS -----------------------------------------------------------
  {
    id: "forecast.ets",
    canonicalName: "FORECAST.ETS",
    category: "statistics",
    localizedNames: {
      en: ["FORECAST.ETS"],
      fr: ["FORECAST.ETS", "PREVISION.ETS"],
    },
    impl(args, ctx, evaluate) {
      return runForecastEts(args, ctx, evaluate);
    },
  },

  // FORECAST.ETS.CONFINT ---------------------------------------------------
  {
    id: "forecast.ets.confint",
    canonicalName: "FORECAST.ETS.CONFINT",
    category: "statistics",
    localizedNames: {
      en: ["FORECAST.ETS.CONFINT"],
      fr: ["FORECAST.ETS.CONFINT", "PREVISION.ETS.INTERVALLE.CONFIANCE"],
    },
    impl(args, ctx, evaluate) {
      return runForecastEtsConfint(args, ctx, evaluate);
    },
  },

  // FORECAST.ETS.SEASONALITY ----------------------------------------------
  {
    id: "forecast.ets.seasonality",
    canonicalName: "FORECAST.ETS.SEASONALITY",
    category: "statistics",
    localizedNames: {
      en: ["FORECAST.ETS.SEASONALITY"],
      fr: ["FORECAST.ETS.SEASONALITY", "PREVISION.ETS.CARACTERESAISONNIER"],
    },
    impl(args, ctx, evaluate) {
      return runForecastEtsSeasonality(args, ctx, evaluate);
    },
  },

  // FORECAST.ETS.STAT ------------------------------------------------------
  {
    id: "forecast.ets.stat",
    canonicalName: "FORECAST.ETS.STAT",
    category: "statistics",
    localizedNames: {
      en: ["FORECAST.ETS.STAT"],
      fr: ["FORECAST.ETS.STAT", "PREVISION.ETS.STAT"],
    },
    impl(args, ctx, evaluate) {
      return runForecastEtsStat(args, ctx, evaluate);
    },
  },

  // LINEST -----------------------------------------------------------------
  {
    id: "linest",
    canonicalName: "LINEST",
    category: "statistics",
    localizedNames: {
      en: ["LINEST"],
      fr: ["LINEST", "DROITEREG"],
    },
    impl(args, ctx, evaluate) {
      return runLinestCore(
        args,
        ctx,
        evaluate,
        identityTransform,
        identityInverse,
      );
    },
  },

  // LOGEST -----------------------------------------------------------------
  {
    id: "logest",
    canonicalName: "LOGEST",
    category: "statistics",
    localizedNames: {
      en: ["LOGEST"],
      fr: ["LOGEST", "LOGREG"],
    },
    impl(args, ctx, evaluate) {
      return runLinestCore(args, ctx, evaluate, logTransform, expInverse);
    },
  },

  // TREND ------------------------------------------------------------------
  {
    id: "trend",
    canonicalName: "TREND",
    category: "statistics",
    localizedNames: {
      en: ["TREND"],
      fr: ["TREND", "TENDANCE"],
    },
    impl(args, ctx, evaluate) {
      return runTrendCore(
        args,
        ctx,
        evaluate,
        identityTransform,
        identityInverse,
      );
    },
  },

  // GROWTH -----------------------------------------------------------------
  {
    id: "growth",
    canonicalName: "GROWTH",
    category: "statistics",
    localizedNames: {
      en: ["GROWTH"],
      fr: ["GROWTH", "CROISSANCE"],
    },
    impl(args, ctx, evaluate) {
      return runTrendCore(args, ctx, evaluate, logTransform, expInverse);
    },
  },
];
