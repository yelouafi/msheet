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
  if (!node || node.type === "omittedArgument") return defaultValue;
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
  if (!node || node.type === "omittedArgument") {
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

function finalizeNumber(value: number): CellValue | SpreadsheetError {
  if (!Number.isFinite(value)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return normalizeFp(value);
}

function wrapArray(
  values: CellValue[][],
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
    const row: CellValue[] = [];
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
  const seRow: CellValue[] = [];
  for (const se of seSlopesReversed) {
    seRow.push(finalizeNumber(se));
  }
  seRow.push(finalizeNumber(diag.seIntercept));

  // Row 2: [r², seY, #N/A, ...]
  const row2: CellValue[] = [finalizeNumber(diag.r2), finalizeNumber(diag.seY)];
  while (row2.length < width) row2.push(naCell);

  // Row 3: [F, df, #N/A, ...]
  const fCell = Number.isFinite(diag.F)
    ? finalizeNumber(diag.F)
    : new SpreadsheetError(ErrorType.NUM);
  const row3: CellValue[] = [fCell, finalizeNumber(diag.df)];
  while (row3.length < width) row3.push(naCell);

  // Row 4: [ssReg, ssRes, #N/A, ...]
  const row4: CellValue[] = [
    finalizeNumber(diag.ssReg),
    finalizeNumber(diag.ssRes),
  ];
  while (row4.length < width) row4.push(naCell);

  const coefRow: CellValue[] = displayRow.map((v) => finalizeNumber(v));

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
  if (!args[2] || args[2].type === "omittedArgument") {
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
  const values: CellValue[][] = [];
  let idx = 0;
  for (let r = 0; r < outH; r++) {
    const row: CellValue[] = [];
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
