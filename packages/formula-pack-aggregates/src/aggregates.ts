import {isCellCoordinate} from "@msheet/core/cell-address";
import type { ASTNode } from "@msheet/formula/ast";
import type { CellValue } from "@msheet/core/types";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { SpreadsheetError, ErrorType, isError, type ErrorType as SpreadsheetErrorType } from "@msheet/core/errors";
import {
  type CollectedVectorizedFormulaFunctionState,
  defineCollectedVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
  type VectorizedFormulaFunctionDefinition,
} from "@msheet/formula/function-runner";
import { getCountArg, sumNumbers } from "@msheet/formula/function-groups/shared";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
  coerceToText,
} from "@msheet/formula/coercion";
import { isNumericValue, parseNumericInputWithSeparators, type NumericValue } from "@msheet/core/numeric";
import { parseTemporalInput } from "@msheet/core/temporal";
import { resolveBooleanLiteral } from "@msheet/formula/localization";
import {
  createReferenceValue,
  createDeferredReferenceValue,
  blankTailStart,
  readReferencePrefix,
  uniformRows,
  isArrayValue,
  isMultiAreaReferenceValue,
  materializeFormulaResult,
  isReferenceValue,
  type FormulaResult,
  type FormulaReferenceValue,
  type FormulaMultiAreaReferenceValue,
} from "@msheet/formula/reference-value";

type AggregateEvalContext = Parameters<NonNullable<FormulaFunctionDefinition["impl"]>>[1];
type AggregateEvaluate = (
  node: ASTNode,
  ctx: AggregateEvalContext,
) => FormulaResult;
type AggregateCollectedFunctionDefinition = VectorizedFormulaFunctionDefinition & {
  parameters: NonNullable<VectorizedFormulaFunctionDefinition["parameters"]>;
};
type CriteriaOperator = "=" | "<>" | ">" | "<" | ">=" | "<=";

interface RangeRef {
  sheet: string;
  startRow: number;
  startCol: number;
  height: number;
  width: number;
}

interface RangeData {
  ref: RangeRef;
  /** Rows up to the host's extent; every row past them is blank. */
  values: CellValue[][];
}

function cellAt(range: RangeData, row: number, col: number): CellValue {
  return range.values[row]?.[col] ?? null;
}

/** Rows to visit across aligned ranges: past all their extents every cell is blank. */
function alignedRows(...ranges: RangeData[]): number {
  return Math.max(...ranges.map(range => range.values.length));
}

/** Blank cells past the visited rows count only when every criterion matches blank. */
function blankTailCount(ref: RangeRef, rows: number, specs: CriteriaSpec[], ctx: AggregateEvalContext): number {
  const tail = (ref.height - rows) * ref.width;
  return tail > 0 && specs.every(spec => matchesCriteria(null, spec, ctx)) ? tail : 0;
}

type AggregateTraversalOptions = {
  /** The host's blank rows past a reference's extent (A:A): "skip" for visitors that
   * ignore blank referenced cells, or a counter. Absent, every cell is visited. */
  blankTail?: "skip" | ((cells: number) => void);
  ignoreErrors?: boolean;
  ignoreFilteredRows?: boolean;
  ignoreHiddenRows?: boolean;
  ignoreNestedAggregates?: boolean;
};

type CriteriaSpec =
  | {
      operator: CriteriaOperator;
      kind: "number";
      value: number;
      rawOperand: string;
    }
  | {
      operator: CriteriaOperator;
      kind: "boolean";
      value: boolean;
      rawOperand: string;
    }
  | {
      operator: CriteriaOperator;
      kind: "error";
      value: SpreadsheetErrorType;
      rawOperand: string;
    }
  | {
      operator: CriteriaOperator;
      kind: "string";
      value: string;
      rawOperand: string;
      wildcard: RegExp | null;
    };

function countReferencedValue(value: FormulaResult): number {
  if (isError(value)) return 0;
  return typeof value === "number" || isNumericValue(value) ? 1 : 0;
}

function countArgumentValue(
  value: FormulaResult,
  ctx: AggregateEvalContext,
): number {
  if (isError(value) || value === null || value === "") return 0;
  if (typeof value === "number" || isNumericValue(value) || typeof value === "boolean") {
    return 1;
  }
  if (typeof value === "string") {
    return getComparableNumber(value, ctx) !== null ? 1 : 0;
  }
  return 0;
}

function defineCollectedVectorizedAggregateFunction<TCollected>(
  definition: AggregateCollectedFunctionDefinition,
  collect: (
    args: ASTNode[],
    ctx: AggregateEvalContext,
    evaluate: AggregateEvaluate,
  ) => CollectedVectorizedFormulaFunctionState<TCollected> | SpreadsheetError,
  implementation: (
    collected: TCollected,
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: AggregateEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineCollectedVectorizedFormulaFunction<TCollected, AggregateEvalContext>(
    definition,
    collect,
    implementation,
  );
}

function isNestedAggregateFunctionCall(arg: ASTNode): boolean {
  return arg.type === "functionCall"
    && (arg.functionId === "subtotal" || arg.functionId === "aggregate");
}

function isNestedAggregateCell(
  sheet: string,
  row: number,
  col: number,
  ctx: AggregateEvalContext,
): boolean {
  const input = ctx.getCellInput?.(sheet, row, col);
  return input !== null
    && input !== undefined
    && /^\s*=\s*(SUBTOTAL|AGGREGATE)\s*\(/i.test(input);
}

function shouldSkipReferencedCell(
  sheet: string,
  row: number,
  ctx: AggregateEvalContext,
  options: AggregateTraversalOptions,
): boolean {
  return !!(
    (options.ignoreFilteredRows && ctx.isRowFiltered?.(sheet, row))
    || (options.ignoreHiddenRows && ctx.isRowManuallyHidden?.(sheet, row))
  );
}

function resolveReferenceValue(
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate?: AggregateEvaluate,
): FormulaReferenceValue | FormulaMultiAreaReferenceValue | SpreadsheetError | null {
  if (arg.type === "range") {
    if (!isCellCoordinate(arg.start.row, arg.start.col) || !isCellCoordinate(arg.end.row, arg.end.col)) return new SpreadsheetError(ErrorType.REF);
    const sheet = arg.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(arg.start.row, arg.end.row);
    const endRow = Math.max(arg.start.row, arg.end.row);
    const startCol = Math.min(arg.start.col, arg.end.col);
    const endCol = Math.max(arg.start.col, arg.end.col);
    // Deferred: range loaders read only to the host's extent; others read on first access.
    return createDeferredReferenceValue({sheet, startRow, startCol, height: (endRow - startRow) + 1, width: (endCol - startCol) + 1},
      target => ctx.getRangeValues(target.sheet, target.startRow, target.startCol,
        target.startRow + target.height - 1, target.startCol + target.width - 1));
  }

  if (arg.type === "cellRef") {
    if (!isCellCoordinate(arg.ref.row, arg.ref.col)) return new SpreadsheetError(ErrorType.REF);
    const sheet = arg.ref.sheet ?? ctx.currentSheet;
    return createReferenceValue({
      sheet,
      startRow: arg.ref.row,
      startCol: arg.ref.col,
      height: 1,
      width: 1,
      values: ctx.getRangeValues(sheet, arg.ref.row, arg.ref.col, arg.ref.row, arg.ref.col),
    });
  }

  if (!evaluate) return null;

  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
  return isReferenceValue(value) || isMultiAreaReferenceValue(value) ? value : null;
}

function evaluateAggregateArgument(
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): FormulaResult {
  // Bare references carry range semantics, while every computed argument must
  // be evaluated only once before classifying its result.
  if (arg.type === "range" || arg.type === "cellRef") {
    return resolveReferenceValue(arg, ctx) ?? new SpreadsheetError(ErrorType.VALUE);
  }
  return evaluate(arg, ctx);
}

function visitArgumentValues(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  visit: (
    arg: ASTNode,
    value: FormulaResult,
    meta: { fromReference: boolean; sheet?: string; row?: number; col?: number },
  ) => SpreadsheetError | void,
  options: AggregateTraversalOptions = {},
): SpreadsheetError | null {
  for (const arg of args) {
    if (options.ignoreNestedAggregates && isNestedAggregateFunctionCall(arg)) {
      continue;
    }

    const resolved = evaluateAggregateArgument(arg, ctx, evaluate);
    if (isError(resolved)) {
      if (options.ignoreErrors) continue;
      const error = visit(arg, resolved, { fromReference: false });
      if (error) return error;
      continue;
    }

    if (isReferenceValue(resolved) || isMultiAreaReferenceValue(resolved)) {
      const areas = isMultiAreaReferenceValue(resolved)
        ? resolved.areas
        : [resolved];
      for (const referenceArea of areas) {
      // Rows past the host's extent are blank: skip or count them without reading.
      const values = options.blankTail ? readReferencePrefix(referenceArea, ctx.getRangeExtent?.bind(ctx)) : referenceArea.values;
      const rows = options.blankTail ? Math.min(referenceArea.height, values.length, blankTailStart(values)) : referenceArea.height;
      if (typeof options.blankTail === "function" && rows < referenceArea.height) options.blankTail((referenceArea.height - rows) * referenceArea.width);
      for (let rowIndex = 0; rowIndex < rows; rowIndex += 1) {
        for (let colIndex = 0; colIndex < referenceArea.width; colIndex += 1) {
          if (
            shouldSkipReferencedCell(
              referenceArea.sheet,
              referenceArea.startRow + rowIndex,
              ctx,
              options,
            )
          ) {
            continue;
          }
          if (
            options.ignoreNestedAggregates
            && isNestedAggregateCell(
              referenceArea.sheet,
              referenceArea.startRow + rowIndex,
              referenceArea.startCol + colIndex,
              ctx,
            )
          ) {
            continue;
          }
          const value = values[rowIndex]?.[colIndex] ?? null;
          if (options.ignoreErrors && isError(value)) continue;
          const error = visit(arg, value, {
            fromReference: true,
            sheet: referenceArea.sheet,
            row: referenceArea.startRow + rowIndex,
            col: referenceArea.startCol + colIndex,
          });
          if (error) return error;
        }
      }
      }
      continue;
    }

    const value = resolved;
    if (isArrayValue(value)) {
      // Expand computed arrays elementwise, mirroring reference traversal.
      for (let rowIndex = 0; rowIndex < value.height; rowIndex += 1) {
        for (let colIndex = 0; colIndex < value.width; colIndex += 1) {
          const cell = value.values[rowIndex]?.[colIndex] ?? null;
          if (options.ignoreErrors && isError(cell)) continue;
          const cellError = visit(arg, cell, { fromReference: true });
          if (cellError) return cellError;
        }
      }
      continue;
    }
    if (options.ignoreErrors && isError(value)) continue;
    const error = visit(arg, value, { fromReference: false });
    if (error) return error;
  }

  return null;
}

/**
 * Excel reference-range coercion rule: text and boolean values in referenced
 * ranges (or computed arrays treated as ranges) are silently ignored, only real
 * numbers / numeric-wrapper values are counted.  Direct scalar arguments
 * (non-reference) still go through full coercion (booleans → 1/0, text
 * numerals → number) — this matches SUM/MIN/MAX/PRODUCT semantics.
 *
 * Pass `ignoreDirectNonNumeric: true` to also skip booleans and text-numerals
 * in direct arguments — this matches AVERAGE semantics where Excel says those
 * arguments are not counted.
 */
function collectNumbersForAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions & { ignoreDirectNonNumeric?: boolean } = {},
) {
  const numbers: ReturnType<AggregateEvalContext["numeric"]["fromNumber"]>[] = [];
  const error = visitArgumentValues(args, ctx, evaluate, (_arg, value, meta) => {
    if (value === null || value === "") return;

    if (meta.fromReference) {
      // Excel: skip text and boolean values from referenced ranges.
      if (typeof value === "string" || typeof value === "boolean") return;
      if (isError(value)) {
        if (options.ignoreErrors) return;
        return value;
      }
      const numeric = coerceScalarToNumeric(materializeFormulaResult(value), ctx.numeric);
      if (isError(numeric)) return numeric;
      numbers.push(numeric);
    } else {
      // Direct scalar argument.
      if (isError(value)) {
        if (options.ignoreErrors) return;
        return value;
      }
      if (options.ignoreDirectNonNumeric) {
        // AVERAGE: ignore direct booleans and text-numeral arguments.
        if (typeof value === "boolean" || typeof value === "string") return;
        if (isArrayValue(value)) return; // arrays handled by visitArgumentValues
        const numeric = coerceScalarToNumeric(materializeFormulaResult(value), ctx.numeric);
        if (isError(numeric)) return;
        numbers.push(numeric);
      } else {
        // SUM / MIN / MAX / PRODUCT: coerce direct booleans and text numerals.
        const numeric = coerceToNumeric(value, ctx.numeric);
        if (isError(numeric)) return numeric;
        numbers.push(numeric);
      }
    }
  }, {...options, blankTail: "skip"});
  if (error) return error;
  return numbers;
}

function getRangeRef(
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate?: AggregateEvaluate,
): RangeRef | SpreadsheetError {
  const reference = resolveReferenceValue(arg, ctx, evaluate);
  if (isError(reference)) return reference;
  if (!reference) return new SpreadsheetError(ErrorType.VALUE);
  if (isMultiAreaReferenceValue(reference)) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return {
    sheet: reference.sheet,
    startRow: reference.startRow,
    startCol: reference.startCol,
    height: reference.height,
    width: reference.width,
  };
}

function loadRangeData(
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate?: AggregateEvaluate,
): RangeData | SpreadsheetError {
  const ref = getRangeRef(arg, ctx, evaluate);
  if (isError(ref)) return ref;
  return loadRangeDataFromRef(ref, ctx);
}

function loadRangeDataFromRef(
  ref: RangeRef,
  ctx: AggregateEvalContext,
): RangeData {
  const endRow = ref.startRow + ref.height - 1, endCol = ref.startCol + ref.width - 1;
  const bottom = ctx.getRangeExtent?.(ref.sheet, ref.startRow, ref.startCol, endRow, endCol) ?? endRow;
  return {
    ref,
    values: bottom < ref.startRow ? [] : ctx.getRangeValues(ref.sheet, ref.startRow, ref.startCol, bottom, ref.startCol + ref.width - 1),
  };
}

function loadAlignedRangeData(
  baseRef: RangeRef,
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate?: AggregateEvaluate,
): RangeData | SpreadsheetError {
  const targetRef = getRangeRef(arg, ctx, evaluate);
  if (isError(targetRef)) return targetRef;
  return loadRangeDataFromRef({
    sheet: targetRef.sheet,
    startRow: targetRef.startRow,
    startCol: targetRef.startCol,
    height: baseRef.height,
    width: baseRef.width,
  }, ctx);
}

function haveSameShape(left: RangeRef, right: RangeRef): boolean {
  return left.height === right.height && left.width === right.width;
}

function getComparableNumber(
  value: CellValue,
  ctx: AggregateEvalContext,
): number | null {
  if (typeof value === "number") return value;
  if (isNumericValue(value)) return ctx.numeric.toApproxNumber(value);
  if (typeof value !== "string" || value.trim() === "") return null;

  const numeric = parseNumericInputWithSeparators(value, {
    locale: ctx.locale,
    decimalSeparator: ctx.decimalSeparator,
    thousandsSeparator: ctx.thousandsSeparator,
  });
  if (numeric) return numeric.value;

  const temporal = parseTemporalInput(
    value,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
  );
  return temporal?.serialNumber ?? null;
}

function getComparableText(value: CellValue, ctx: AggregateEvalContext): string {
  return coerceScalarToText(value, ctx.numeric);
}

function parseCriteriaString(
  criteria: string,
  ctx: AggregateEvalContext,
): CriteriaSpec {
  const match = criteria.match(/^(<=|>=|<>|=|<|>)(.*)$/s);
  const operator = (match?.[1] ?? "=") as CriteriaOperator;
  const rawOperand = match?.[2] ?? criteria;

  const booleanValue = resolveBooleanLiteral(rawOperand.trim());
  if (booleanValue !== null) {
    return {
      operator,
      kind: "boolean",
      value: booleanValue,
      rawOperand,
    };
  }

  const numeric = parseNumericInputWithSeparators(rawOperand, {
    locale: ctx.locale,
    decimalSeparator: ctx.decimalSeparator,
    thousandsSeparator: ctx.thousandsSeparator,
  });
  if (numeric) {
    return {
      operator,
      kind: "number",
      value: numeric.value,
      rawOperand,
    };
  }

  const temporal = parseTemporalInput(
    rawOperand,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
  );
  if (temporal) {
    return {
      operator,
      kind: "number",
      value: temporal.serialNumber,
      rawOperand,
    };
  }

  return {
    operator,
    kind: "string",
    value: rawOperand,
    rawOperand,
    wildcard: hasWildcard(rawOperand) && (operator === "=" || operator === "<>")
      ? compileWildcardPattern(rawOperand)
      : null,
  };
}

function buildCriteriaSpec(
  criteria: FormulaResult,
  ctx: AggregateEvalContext,
): CriteriaSpec {
  // Excel: an empty (null) criteria reference is treated as 0, not as "".
  if (criteria === null) {
    return {
      operator: "=",
      kind: "number",
      value: 0,
      rawOperand: "0",
    };
  }

  if (isError(criteria)) {
    return {
      operator: "=",
      kind: "error",
      value: criteria.type,
      rawOperand: criteria.toString(),
    };
  }

  if (typeof criteria === "boolean") {
    return {
      operator: "=",
      kind: "boolean",
      value: criteria,
      rawOperand: criteria ? "TRUE" : "FALSE",
    };
  }

  if (typeof criteria === "number") {
    return {
      operator: "=",
      kind: "number",
      value: criteria,
      rawOperand: coerceScalarToText(criteria, ctx.numeric),
    };
  }

  if (isNumericValue(criteria)) {
    const value = ctx.numeric.toApproxNumber(criteria);
    return {
      operator: "=",
      kind: "number",
      value,
      rawOperand: coerceScalarToText(criteria, ctx.numeric),
    };
  }

  return parseCriteriaString(coerceToText(criteria, ctx.numeric), ctx);
}

function evaluateCriteriaArg(
  arg: ASTNode | undefined,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): FormulaResult {
  return !arg || arg.type === "omitted" ? null : evaluate(arg, ctx);
}

function hasWildcard(text: string): boolean {
  let escaped = false;
  for (const char of text) {
    if (escaped) {
      escaped = false;
      continue;
    }
    if (char === "~") {
      escaped = true;
      continue;
    }
    if (char === "*" || char === "?") return true;
  }
  return false;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function compileWildcardPattern(pattern: string): RegExp {
  let regexSource = "";
  let escaped = false;
  for (const char of pattern) {
    if (escaped) {
      regexSource += escapeRegExp(char);
      escaped = false;
      continue;
    }
    if (char === "~") {
      escaped = true;
      continue;
    }
    if (char === "*") {
      regexSource += ".*";
      continue;
    }
    if (char === "?") {
      regexSource += ".";
      continue;
    }
    regexSource += escapeRegExp(char);
  }
  if (escaped) regexSource += escapeRegExp("~");
  return new RegExp(`^${regexSource}$`, "i");
}

function compareNumbers(
  operator: CriteriaOperator,
  left: number,
  right: number,
): boolean {
  switch (operator) {
    case "=":
      return left === right;
    case "<>":
      return left !== right;
    case ">":
      return left > right;
    case "<":
      return left < right;
    case ">=":
      return left >= right;
    case "<=":
      return left <= right;
  }
}

function compareText(
  operator: CriteriaOperator,
  left: string,
  right: string,
): boolean {
  const normalizedLeft = left.toLowerCase();
  const normalizedRight = right.toLowerCase();

  switch (operator) {
    case "=":
      return normalizedLeft === normalizedRight;
    case "<>":
      return normalizedLeft !== normalizedRight;
    case ">":
      return normalizedLeft > normalizedRight;
    case "<":
      return normalizedLeft < normalizedRight;
    case ">=":
      return normalizedLeft >= normalizedRight;
    case "<=":
      return normalizedLeft <= normalizedRight;
  }
}

function matchesCriteria(
  value: CellValue,
  spec: CriteriaSpec,
  ctx: AggregateEvalContext,
): boolean {
  // Excel 16.114.1, probed 2026-11-02: a blank cell matches only "" / "=" and a
  // "<>" with an operand ("<>x", "<>0"); never "*", 0, "<5" or "<z".
  if (value === null) return spec.operator === "=" ? spec.rawOperand === "" : spec.operator === "<>" && spec.rawOperand !== "";
  switch (spec.kind) {
    case "number": {
      // Numeric equality retains locale parsing for L2. All other numeric
      // criteria exclude text, except <> which counts every text cell.
      if (typeof value === "string" && spec.operator !== "=") return spec.operator === "<>";
      const comparableNumber = getComparableNumber(value, ctx);
      if (comparableNumber !== null) {
        return compareNumbers(spec.operator, comparableNumber, spec.value);
      }
      if (spec.operator === "=" || spec.operator === "<>") {
        return compareText(spec.operator, getComparableText(value, ctx), spec.rawOperand);
      }
      return false;
    }

    case "boolean": {
      if (typeof value !== "boolean") return spec.operator === "<>";
      return compareText(spec.operator, value ? "TRUE" : "FALSE", spec.value ? "TRUE" : "FALSE");
    }

    case "error": {
      if (isError(value)) {
        return compareText(spec.operator, value.type, spec.value);
      }
      if (spec.operator === "=" || spec.operator === "<>") {
        return compareText(spec.operator, getComparableText(value, ctx), spec.rawOperand);
      }
      return false;
    }

    case "string": {
      const comparableText = getComparableText(value, ctx);
      if (spec.wildcard) {
        // Excel 16.114.1: wildcards match text only; "<>*" matches numbers too.
        const matched = typeof value === "string" && spec.wildcard.test(comparableText);
        return spec.operator === "=" ? matched : !matched;
      }
      return compareText(spec.operator, comparableText, spec.value);
    }
  }
}

function addMatchedValue(
  total: ReturnType<AggregateEvalContext["numeric"]["fromNumber"]>,
  value: CellValue,
  ctx: AggregateEvalContext,
): ReturnType<AggregateEvalContext["numeric"]["fromNumber"]> | SpreadsheetError {
  if (isError(value)) return value;
  if (value === null || typeof value === "string") return total;

  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) {
    if (typeof value === "string") return total;
    return numeric;
  }

  return ctx.numeric.add(total, numeric);
}

function countAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  let count = 0;
  const error = visitArgumentValues(args, ctx, evaluate, (_arg, value, meta) => {
    count += meta.fromReference
      ? countReferencedValue(value)
      : countArgumentValue(value, ctx);
  }, {...options, blankTail: "skip"});
  if (error) return error;
  return ctx.numeric.fromNumber(count);
}

function countAAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  let count = 0;
  const error = visitArgumentValues(args, ctx, evaluate, (_arg, value) => {
    if (value !== null) count += 1;
  }, {...options, blankTail: "skip"});
  if (error) return error;
  return ctx.numeric.fromNumber(count);
}

function sumAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;
  return sumNumbers(nums, ctx);
}

function averageAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, {
    ...options,
    ignoreDirectNonNumeric: true,
  });
  if (isError(nums)) return nums;
  if (nums.length === 0) return new SpreadsheetError(ErrorType.DIV0);
  return ctx.numeric.div(
    sumNumbers(nums, ctx),
    ctx.numeric.fromNumber(nums.length),
  );
}

function minAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;
  if (nums.length === 0) return ctx.numeric.fromNumber(0);
  return nums.reduce((smallest, current) =>
    ctx.numeric.compare(current, smallest) < 0 ? current : smallest,
  );
}

function maxAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;
  if (nums.length === 0) return ctx.numeric.fromNumber(0);
  return nums.reduce((largest, current) =>
    ctx.numeric.compare(current, largest) > 0 ? current : largest,
  );
}

function productAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE);
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;
  let product = ctx.numeric.fromNumber(1);
  for (const value of nums) {
    product = ctx.numeric.mul(product, value);
  }
  return product;
}

function varianceFromNumbers(
  nums: NumericValue[],
  ctx: AggregateEvalContext,
  sample: boolean,
): NumericValue | SpreadsheetError {
  const requiredCount = sample ? 2 : 1;
  if (nums.length < requiredCount) return new SpreadsheetError(ErrorType.DIV0);

  const values = nums.map((n) => ctx.numeric.toApproxNumber(n));
  const mean = values.reduce((total, value) => total + value, 0) / values.length;
  const squaredDeviations = values.reduce(
    (total, value) => total + ((value - mean) ** 2),
    0,
  );
  const denominator = sample ? values.length - 1 : values.length;
  return ctx.numeric.fromNumber(squaredDeviations / denominator);
}

function varianceAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  sample: boolean,
  options: AggregateTraversalOptions = {},
): NumericValue | SpreadsheetError {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;
  return varianceFromNumbers(nums, ctx, sample);
}

function stdevAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  sample: boolean,
  options: AggregateTraversalOptions = {},
): CellValue {
  const variance = varianceAggregate(args, ctx, evaluate, sample, options);
  if (isError(variance)) return variance;
  return ctx.numeric.fromNumber(Math.sqrt(ctx.numeric.toApproxNumber(variance)));
}

function medianAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;
  if (nums.length === 0) return new SpreadsheetError(ErrorType.NUM);
  const sorted = nums
    .map((n) => ctx.numeric.toApproxNumber(n))
    .sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  const median =
    sorted.length % 2 === 1
      ? sorted[mid]
      : (sorted[mid - 1] + sorted[mid]) / 2;
  return ctx.numeric.fromNumber(median);
}

function largeAggregate(
  dataArgs: ASTNode[],
  k: number,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  if (k < 1) return new SpreadsheetError(ErrorType.NUM);
  const nums = collectNumbersForAggregate(dataArgs, ctx, evaluate, options);
  if (isError(nums)) return nums;
  if (k > nums.length) return new SpreadsheetError(ErrorType.NUM);
  const sorted = nums
    .map((n) => ctx.numeric.toApproxNumber(n))
    .sort((a, b) => b - a); // descending
  return ctx.numeric.fromNumber(sorted[k - 1]);
}

function smallAggregate(
  dataArgs: ASTNode[],
  k: number,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  if (k < 1) return new SpreadsheetError(ErrorType.NUM);
  const nums = collectNumbersForAggregate(dataArgs, ctx, evaluate, options);
  if (isError(nums)) return nums;
  if (k > nums.length) return new SpreadsheetError(ErrorType.NUM);
  const sorted = nums
    .map((n) => ctx.numeric.toApproxNumber(n))
    .sort((a, b) => a - b);
  return ctx.numeric.fromNumber(sorted[k - 1]);
}

function collectSortedNumbersForAggregate(
  dataArgs: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): number[] | SpreadsheetError {
  const nums = collectNumbersForAggregate(dataArgs, ctx, evaluate, options);
  if (isError(nums)) return nums;
  if (nums.length === 0) return new SpreadsheetError(ErrorType.NUM);
  return nums
    .map((n) => ctx.numeric.toApproxNumber(n))
    .sort((a, b) => a - b);
}

function percentileInc(sorted: readonly number[], k: number): number {
  const index = k * (sorted.length - 1);
  const lo = Math.floor(index);
  const hi = Math.ceil(index);
  if (lo === hi) return sorted[lo]!;
  return sorted[lo]! + ((index - lo) * (sorted[hi]! - sorted[lo]!));
}

function percentileExc(sorted: readonly number[], k: number): number | SpreadsheetError {
  if (k <= 0 || k >= 1) return new SpreadsheetError(ErrorType.NUM);
  if (k <= 1 / (sorted.length + 1) || k >= sorted.length / (sorted.length + 1)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const index = (k * (sorted.length + 1)) - 1;
  const lo = Math.floor(index);
  const hi = Math.ceil(index);
  if (lo === hi) return sorted[lo]!;
  return sorted[lo]! + ((index - lo) * (sorted[hi]! - sorted[lo]!));
}

function percentileAggregate(
  dataArgs: ASTNode[],
  k: number,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  exclusive: boolean,
  options: AggregateTraversalOptions = {},
): CellValue {
  const sorted = collectSortedNumbersForAggregate(dataArgs, ctx, evaluate, options);
  if (isError(sorted)) return sorted;
  if (!exclusive && (k < 0 || k > 1)) return new SpreadsheetError(ErrorType.NUM);
  const percentile = exclusive ? percentileExc(sorted, k) : percentileInc(sorted, k);
  if (isError(percentile)) return percentile;
  return ctx.numeric.fromNumber(percentile);
}

function quartileAggregate(
  dataArgs: ASTNode[],
  quart: number,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  exclusive: boolean,
  options: AggregateTraversalOptions = {},
): CellValue {
  if (exclusive ? quart < 1 || quart > 3 : quart < 0 || quart > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return percentileAggregate(dataArgs, quart / 4, ctx, evaluate, exclusive, options);
}

function applyAggregateByCode(
  functionNum: number,
  dataArgs: ASTNode[],
  k: number | null,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  switch (functionNum) {
    case 1:
      return averageAggregate(dataArgs, ctx, evaluate, options);
    case 2:
      return countAggregate(dataArgs, ctx, evaluate, options);
    case 3:
      return countAAggregate(dataArgs, ctx, evaluate, options);
    case 4:
      return maxAggregate(dataArgs, ctx, evaluate, options);
    case 5:
      return minAggregate(dataArgs, ctx, evaluate, options);
    case 6:
      return productAggregate(dataArgs, ctx, evaluate, options);
    case 7:
      return stdevAggregate(dataArgs, ctx, evaluate, true, options);
    case 8:
      return stdevAggregate(dataArgs, ctx, evaluate, false, options);
    case 9:
      return sumAggregate(dataArgs, ctx, evaluate, options);
    case 10:
      return varianceAggregate(dataArgs, ctx, evaluate, true, options);
    case 11:
      return varianceAggregate(dataArgs, ctx, evaluate, false, options);
    case 12:
      return medianAggregate(dataArgs, ctx, evaluate, options);
    case 13:
      return modeAggregate(dataArgs, ctx, evaluate, options);
    case 14: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return largeAggregate(dataArgs, k, ctx, evaluate, options);
    }
    case 15: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return smallAggregate(dataArgs, k, ctx, evaluate, options);
    }
    case 16: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return percentileAggregate(dataArgs, k, ctx, evaluate, false, options);
    }
    case 17: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return quartileAggregate(dataArgs, k, ctx, evaluate, false, options);
    }
    case 18: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return percentileAggregate(dataArgs, k, ctx, evaluate, true, options);
    }
    case 19: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return quartileAggregate(dataArgs, k, ctx, evaluate, true, options);
    }
    default:
      return new SpreadsheetError(ErrorType.VALUE);
  }
}

// Function numbers that require an additional k/quart argument.
const EXTRA_ARG_FUNCTION_NUMS = new Set([14, 15, 16, 17, 18, 19]);

function getAggregateExtraArg(
  functionNum: number,
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): number | SpreadsheetError {
  const value = evaluate(arg, ctx);
  if (functionNum === 16 || functionNum === 18) {
    const numeric = coerceToNumeric(value, ctx.numeric);
    if (isError(numeric)) return numeric;
    return ctx.numeric.toApproxNumber(numeric);
  }
  return getCountArg(value, ctx);
}

function resolveSubtotalFunctionNum(functionNum: number): {
  normalizedFunctionNum: number;
  ignoreHiddenRows: boolean;
} | SpreadsheetError {
  const ignoreHiddenRows = functionNum >= 100;
  const normalizedFunctionNum = ignoreHiddenRows ? functionNum - 100 : functionNum;
  if (
    (functionNum >= 1 && functionNum <= 11)
    || (functionNum >= 101 && functionNum <= 111)
  ) {
    return { normalizedFunctionNum, ignoreHiddenRows };
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

function subtotalAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);
  const functionNum = getCountArg(evaluate(args[0], ctx), ctx);
  if (isError(functionNum)) return functionNum;
  const subtotalFunction = resolveSubtotalFunctionNum(functionNum);
  if (isError(subtotalFunction)) return subtotalFunction;
  return applyAggregateByCode(subtotalFunction.normalizedFunctionNum, args.slice(1), null, ctx, evaluate, {
    ignoreFilteredRows: true,
    ignoreHiddenRows: subtotalFunction.ignoreHiddenRows,
    ignoreNestedAggregates: true,
  });
}

function aggregateAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 3) return new SpreadsheetError(ErrorType.VALUE);

  const functionNum = getCountArg(evaluate(args[0], ctx), ctx);
  if (isError(functionNum)) return functionNum;
  const option = getCountArg(evaluate(args[1], ctx), ctx);
  if (isError(option)) return option;
  if (option < 0 || option > 7) return new SpreadsheetError(ErrorType.VALUE);

  const ignoreHiddenRows = option === 1 || option === 3 || option === 5 || option === 7;
  const traversalOptions: AggregateTraversalOptions = {
    ignoreErrors: option === 2 || option === 3 || option === 6 || option === 7,
    ignoreFilteredRows: ignoreHiddenRows,
    ignoreHiddenRows,
    ignoreNestedAggregates: option >= 0 && option <= 3,
  };

  // k-arg functions: the last argument after the data range(s) is the rank k.
  if (EXTRA_ARG_FUNCTION_NUMS.has(functionNum)) {
    // Expect at least 4 args: function_num, option, ref, k/quart
    if (args.length < 4) return new SpreadsheetError(ErrorType.VALUE);
    const kValue = getAggregateExtraArg(functionNum, args[args.length - 1], ctx, evaluate);
    if (isError(kValue)) return kValue;
    const dataArgs = args.slice(2, args.length - 1);
    return applyAggregateByCode(functionNum, dataArgs, kValue, ctx, evaluate, traversalOptions);
  }

  return applyAggregateByCode(functionNum, args.slice(2), null, ctx, evaluate, traversalOptions);
}

function countIfAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

  const range = loadRangeData(args[0], ctx, evaluate);
  if (isError(range)) return range;
  const criteria = evaluate(args[1], ctx);
  const spec = buildCriteriaSpec(criteria, ctx);

  let count = blankTailCount(range.ref, range.values.length, [spec], ctx);
  for (const row of range.values) {
    for (const value of row) {
      if (matchesCriteria(value, spec, ctx)) count += 1;
    }
  }

  return ctx.numeric.fromNumber(count);
}

function sumIfAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);

  const criteriaRange = loadRangeData(args[0], ctx, evaluate);
  if (isError(criteriaRange)) return criteriaRange;
  const resultRange = args.length === 3
    ? loadAlignedRangeData(criteriaRange.ref, args[2], ctx, evaluate)
    : criteriaRange;
  if (isError(resultRange)) return resultRange;

  const criteria = evaluate(args[1], ctx);
  const spec = buildCriteriaSpec(criteria, ctx);

  let total = ctx.numeric.fromNumber(0);
  const rows = alignedRows(criteriaRange, resultRange);
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < criteriaRange.ref.width; col++) {
      if (!matchesCriteria(cellAt(criteriaRange, row, col), spec, ctx)) continue;
      const nextTotal = addMatchedValue(total, cellAt(resultRange, row, col), ctx);
      if (isError(nextTotal)) return nextTotal;
      total = nextTotal;
    }
  }

  return total;
}

function averageIfAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);

  const criteriaRange = loadRangeData(args[0], ctx, evaluate);
  if (isError(criteriaRange)) return criteriaRange;
  const resultRange = args.length === 3
    ? loadAlignedRangeData(criteriaRange.ref, args[2], ctx, evaluate)
    : criteriaRange;
  if (isError(resultRange)) return resultRange;

  const criteria = evaluate(args[1], ctx);
  const spec = buildCriteriaSpec(criteria, ctx);

  let total = ctx.numeric.fromNumber(0);
  let count = 0;

  const rows = alignedRows(criteriaRange, resultRange);
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < criteriaRange.ref.width; col++) {
      if (!matchesCriteria(cellAt(criteriaRange, row, col), spec, ctx)) continue;
      const candidate = cellAt(resultRange, row, col);
      if (isError(candidate)) return candidate;
      if (candidate === null || typeof candidate === "string") continue;

      const numeric = coerceScalarToNumeric(candidate, ctx.numeric);
      if (isError(numeric)) {
        if (typeof candidate === "string") continue;
        return numeric;
      }

      total = ctx.numeric.add(total, numeric);
      count += 1;
    }
  }

  if (count === 0) return new SpreadsheetError(ErrorType.DIV0);
  return ctx.numeric.div(total, ctx.numeric.fromNumber(count));
}

function countIfsAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 2 || args.length % 2 !== 0) return new SpreadsheetError(ErrorType.VALUE);

  const range = loadRangeData(args[0], ctx, evaluate);
  if (isError(range)) return range;

  const criteriaPairs: Array<{ range: RangeData; spec: CriteriaSpec }> = [];
  for (let index = 0; index < args.length; index += 2) {
    const nextRange = loadRangeData(args[index], ctx, evaluate);
    if (isError(nextRange)) return nextRange;
    if (!haveSameShape(range.ref, nextRange.ref)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    criteriaPairs.push({
      range: nextRange,
      spec: buildCriteriaSpec(evaluateCriteriaArg(args[index + 1], ctx, evaluate), ctx),
    });
  }

  const rows = alignedRows(range, ...criteriaPairs.map(pair => pair.range));
  let count = blankTailCount(range.ref, rows, criteriaPairs.map(pair => pair.spec), ctx);
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < range.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(cellAt(pair.range, row, col), pair.spec, ctx)
      );
      if (matchesAll) count += 1;
    }
  }

  return ctx.numeric.fromNumber(count);
}

function sumIfsAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 3 || args.length % 2 !== 1) return new SpreadsheetError(ErrorType.VALUE);

  const sumRange = loadRangeData(args[0], ctx, evaluate);
  if (isError(sumRange)) return sumRange;

  const criteriaPairs: Array<{ range: RangeData; spec: CriteriaSpec }> = [];
  for (let index = 1; index < args.length; index += 2) {
    const nextRange = loadRangeData(args[index], ctx, evaluate);
    if (isError(nextRange)) return nextRange;
    if (!haveSameShape(sumRange.ref, nextRange.ref)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    criteriaPairs.push({
      range: nextRange,
      spec: buildCriteriaSpec(evaluateCriteriaArg(args[index + 1], ctx, evaluate), ctx),
    });
  }

  let total = ctx.numeric.fromNumber(0);
  const rows = alignedRows(sumRange, ...criteriaPairs.map(pair => pair.range));
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < sumRange.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(cellAt(pair.range, row, col), pair.spec, ctx)
      );
      if (!matchesAll) continue;
      const nextTotal = addMatchedValue(total, cellAt(sumRange, row, col), ctx);
      if (isError(nextTotal)) return nextTotal;
      total = nextTotal;
    }
  }

  return total;
}

function averageIfsAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 3 || args.length % 2 !== 1) return new SpreadsheetError(ErrorType.VALUE);

  const averageRange = loadRangeData(args[0], ctx, evaluate);
  if (isError(averageRange)) return averageRange;

  const criteriaPairs: Array<{ range: RangeData; spec: CriteriaSpec }> = [];
  for (let index = 1; index < args.length; index += 2) {
    const nextRange = loadRangeData(args[index], ctx, evaluate);
    if (isError(nextRange)) return nextRange;
    if (!haveSameShape(averageRange.ref, nextRange.ref)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    criteriaPairs.push({
      range: nextRange,
      spec: buildCriteriaSpec(evaluateCriteriaArg(args[index + 1], ctx, evaluate), ctx),
    });
  }

  let total = ctx.numeric.fromNumber(0);
  let count = 0;
  const rows = alignedRows(averageRange, ...criteriaPairs.map(pair => pair.range));
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < averageRange.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(cellAt(pair.range, row, col), pair.spec, ctx)
      );
      if (!matchesAll) continue;

      const candidate = cellAt(averageRange, row, col);
      if (isError(candidate)) return candidate;
      if (candidate === null || typeof candidate === "string") continue;

      const numeric = coerceScalarToNumeric(candidate, ctx.numeric);
      if (isError(numeric)) {
        if (typeof candidate === "string") continue;
        return numeric;
      }

      total = ctx.numeric.add(total, numeric);
      count += 1;
    }
  }

  if (count === 0) return new SpreadsheetError(ErrorType.DIV0);
  return ctx.numeric.div(total, ctx.numeric.fromNumber(count));
}

/**
 * AVERAGEA – like AVERAGE but: text in refs → 0, booleans in refs → 1/0.
 * Direct text-numerals and booleans are still coerced. Empty cells ignored.
 */
function averageAAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  let total = ctx.numeric.fromNumber(0);
  let count = 0;
  const error = visitArgumentValues(args, ctx, evaluate, (_arg, value, meta) => {
    if (value === null || value === "") return;
    if (meta.fromReference) {
      if (isError(value)) return value;
      if (typeof value === "boolean") {
        total = ctx.numeric.add(total, ctx.numeric.fromNumber(value ? 1 : 0));
        count += 1;
        return;
      }
      if (typeof value === "string") {
        // text in refs → 0
        total = ctx.numeric.add(total, ctx.numeric.fromNumber(0));
        count += 1;
        return;
      }
      const numeric = coerceScalarToNumeric(materializeFormulaResult(value), ctx.numeric);
      if (isError(numeric)) return numeric;
      total = ctx.numeric.add(total, numeric);
      count += 1;
    } else {
      // direct scalar: coerce booleans and text-numerals normally
      if (isError(value)) return value;
      const numeric = coerceToNumeric(value, ctx.numeric);
      if (isError(numeric)) return numeric;
      total = ctx.numeric.add(total, numeric);
      count += 1;
    }
  }, {blankTail: "skip"});
  if (error) return error;
  if (count === 0) return new SpreadsheetError(ErrorType.DIV0);
  return ctx.numeric.div(total, ctx.numeric.fromNumber(count));
}

/**
 * MAXA – like MAX but text in refs → 0, booleans in refs → 1/0.
 * No values → 0 (not #NUM!).
 */
function maxAAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  let max: number | null = null;
  const error = visitArgumentValues(args, ctx, evaluate, (_arg, value, meta) => {
    if (value === null || value === "") return;
    let numVal: number;
    if (meta.fromReference) {
      if (isError(value)) return value;
      if (typeof value === "boolean") {
        numVal = value ? 1 : 0;
      } else if (typeof value === "string") {
        numVal = 0;
      } else {
        const numeric = coerceScalarToNumeric(materializeFormulaResult(value), ctx.numeric);
        if (isError(numeric)) return numeric;
        numVal = ctx.numeric.toApproxNumber(numeric);
      }
    } else {
      if (isError(value)) return value;
      const numeric = coerceToNumeric(value, ctx.numeric);
      if (isError(numeric)) return numeric;
      numVal = ctx.numeric.toApproxNumber(numeric);
    }
    if (max === null || numVal > max) max = numVal;
  }, {blankTail: "skip"});
  if (error) return error;
  return ctx.numeric.fromNumber(max ?? 0);
}

/**
 * MINA – like MIN but text in refs → 0, booleans in refs → 1/0.
 * No values → 0 (not #NUM!).
 */
function minAAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  let min: number | null = null;
  const error = visitArgumentValues(args, ctx, evaluate, (_arg, value, meta) => {
    if (value === null || value === "") return;
    let numVal: number;
    if (meta.fromReference) {
      if (isError(value)) return value;
      if (typeof value === "boolean") {
        numVal = value ? 1 : 0;
      } else if (typeof value === "string") {
        numVal = 0;
      } else {
        const numeric = coerceScalarToNumeric(materializeFormulaResult(value), ctx.numeric);
        if (isError(numeric)) return numeric;
        numVal = ctx.numeric.toApproxNumber(numeric);
      }
    } else {
      if (isError(value)) return value;
      const numeric = coerceToNumeric(value, ctx.numeric);
      if (isError(numeric)) return numeric;
      numVal = ctx.numeric.toApproxNumber(numeric);
    }
    if (min === null || numVal < min) min = numVal;
  }, {blankTail: "skip"});
  if (error) return error;
  return ctx.numeric.fromNumber(min ?? 0);
}

/**
 * MAXIFS(max_range, criteria_range1, criteria1, ...)
 * Returns max of max_range values where all criteria match. No match → 0.
 */
function maxIfsAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 3 || args.length % 2 !== 1) return new SpreadsheetError(ErrorType.VALUE);

  const maxRange = loadRangeData(args[0], ctx, evaluate);
  if (isError(maxRange)) return maxRange;

  const criteriaPairs: Array<{ range: RangeData; spec: CriteriaSpec }> = [];
  for (let index = 1; index < args.length; index += 2) {
    const nextRange = loadRangeData(args[index], ctx, evaluate);
    if (isError(nextRange)) return nextRange;
    if (!haveSameShape(maxRange.ref, nextRange.ref)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    criteriaPairs.push({
      range: nextRange,
      spec: buildCriteriaSpec(evaluateCriteriaArg(args[index + 1], ctx, evaluate), ctx),
    });
  }

  let max: number | null = null;
  const rows = alignedRows(maxRange, ...criteriaPairs.map(pair => pair.range));
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < maxRange.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(cellAt(pair.range, row, col), pair.spec, ctx)
      );
      if (!matchesAll) continue;
      const candidate = cellAt(maxRange, row, col);
      if (candidate === null || candidate === "" || typeof candidate === "string" || typeof candidate === "boolean") continue;
      if (isError(candidate)) continue;
      const numeric = coerceScalarToNumeric(candidate, ctx.numeric);
      if (isError(numeric)) continue;
      const numVal = ctx.numeric.toApproxNumber(numeric);
      if (max === null || numVal > max) max = numVal;
    }
  }

  return ctx.numeric.fromNumber(max ?? 0);
}

/**
 * MINIFS(min_range, criteria_range1, criteria1, ...)
 * Returns min of min_range values where all criteria match. No match → 0.
 */
function minIfsAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 3 || args.length % 2 !== 1) return new SpreadsheetError(ErrorType.VALUE);

  const minRange = loadRangeData(args[0], ctx, evaluate);
  if (isError(minRange)) return minRange;

  const criteriaPairs: Array<{ range: RangeData; spec: CriteriaSpec }> = [];
  for (let index = 1; index < args.length; index += 2) {
    const nextRange = loadRangeData(args[index], ctx, evaluate);
    if (isError(nextRange)) return nextRange;
    if (!haveSameShape(minRange.ref, nextRange.ref)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    criteriaPairs.push({
      range: nextRange,
      spec: buildCriteriaSpec(evaluateCriteriaArg(args[index + 1], ctx, evaluate), ctx),
    });
  }

  let min: number | null = null;
  const rows = alignedRows(minRange, ...criteriaPairs.map(pair => pair.range));
  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < minRange.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(cellAt(pair.range, row, col), pair.spec, ctx)
      );
      if (!matchesAll) continue;
      const candidate = cellAt(minRange, row, col);
      if (candidate === null || candidate === "" || typeof candidate === "string" || typeof candidate === "boolean") continue;
      if (isError(candidate)) continue;
      const numeric = coerceScalarToNumeric(candidate, ctx.numeric);
      if (isError(numeric)) continue;
      const numVal = ctx.numeric.toApproxNumber(numeric);
      if (min === null || numVal < min) min = numVal;
    }
  }

  return ctx.numeric.fromNumber(min ?? 0);
}

/**
 * MODE / MODE.SNGL – most frequently occurring value. Ties → first (lowest).
 * No duplicates → #N/A.
 */
function modeAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
  options: AggregateTraversalOptions = {},
): CellValue {
  const nums = collectNumbersForAggregate(args, ctx, evaluate, options);
  if (isError(nums)) return nums;

  if (nums.length === 0) return new SpreadsheetError(ErrorType.NA);

  // Build frequency map; preserve insertion order to resolve ties by first encountered.
  const freqMap = new Map<number, number>();
  const order: number[] = [];
  for (const n of nums) {
    const v = ctx.numeric.toApproxNumber(n);
    if (!freqMap.has(v)) {
      freqMap.set(v, 0);
      order.push(v);
    }
    freqMap.set(v, (freqMap.get(v) as number) + 1);
  }

  let modeValue: number | null = null;
  let maxFreq = 0;
  for (const v of order) {
    const freq = freqMap.get(v) as number;
    if (freq > maxFreq) {
      maxFreq = freq;
      modeValue = v;
    }
  }

  if (maxFreq < 2) return new SpreadsheetError(ErrorType.NA);
  return ctx.numeric.fromNumber(modeValue as number);
}

const rankEqVectorizedAggregate = defineCollectedVectorizedAggregateFunction(
  {
    id: "rank.eq.vectorized",
    canonicalName: "RANK.EQ.VECTORIZED",
    category: "statistical",
    parameters: [
      { kind: "approx-number" },
      { kind: "approx-number", optional: true, defaultValue: 0 },
    ],
  },
  (args, ctx, evaluate) => {
    if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
    const refNums = collectNumbersForAggregate([args[1]], ctx, evaluate);
    if (isError(refNums)) return refNums;
    return {
      collected: refNums.map((n) => ctx.numeric.toApproxNumber(n)),
      liftedArgs: args[2] && args[2].type !== "omitted"
        ? [args[0], args[2]]
        : [args[0]],
    };
  },
  (approxNums, [target, order], ctx) => {
    const targetValue = target as number;
    const orderValue = order as number;
    const descending = orderValue === 0;

    const found = approxNums.some((value) => value === targetValue);
    if (!found) return new SpreadsheetError(ErrorType.NA);

    let rank = 1;
    for (const value of approxNums) {
      if (descending ? value > targetValue : value < targetValue) {
        rank += 1;
      }
    }

    return ctx.numeric.fromNumber(rank);
  },
);

const rankAvgVectorizedAggregate = defineCollectedVectorizedAggregateFunction(
  {
    id: "rank.avg.vectorized",
    canonicalName: "RANK.AVG.VECTORIZED",
    category: "statistical",
    parameters: [
      { kind: "approx-number" },
      { kind: "approx-number", optional: true, defaultValue: 0 },
    ],
  },
  (args, ctx, evaluate) => {
    if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
    const refNums = collectNumbersForAggregate([args[1]], ctx, evaluate);
    if (isError(refNums)) return refNums;
    return {
      collected: refNums.map((n) => ctx.numeric.toApproxNumber(n)),
      liftedArgs: args[2] && args[2].type !== "omitted"
        ? [args[0], args[2]]
        : [args[0]],
    };
  },
  (approxNums, [target, order], ctx) => {
    const targetValue = target as number;
    const orderValue = order as number;
    const descending = orderValue === 0;

    const found = approxNums.some((value) => value === targetValue);
    if (!found) return new SpreadsheetError(ErrorType.NA);

    let betterCount = 0;
    let tieCount = 0;
    for (const value of approxNums) {
      if (descending ? value > targetValue : value < targetValue) betterCount += 1;
      if (value === targetValue) tieCount += 1;
    }

    return ctx.numeric.fromNumber(betterCount + (tieCount + 1) / 2);
  },
);

/**
 * RANK / RANK.EQ – rank of number in ref range (descending by default).
 * Ties get the same (lower) rank. Number not in range → #N/A.
 */
function rankEqAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): FormulaResult {
  return rankEqVectorizedAggregate.impl(args, ctx, evaluate);
}

/**
 * RANK.AVG – like RANK.EQ but tied values get the average of their ranks.
 */
function rankAvgAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): FormulaResult {
  return rankAvgVectorizedAggregate.impl(args, ctx, evaluate);
}

/**
 * SUMPRODUCT(array1, [array2, ...])
 * Multiplies corresponding elements and sums. Text/blank → 0. Shape mismatch → #VALUE!.
 */
function sumProductAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE);

  // Each argument as numbers. Rows from `start` on all equal `tail`: a whole column's blank
  // rows, or a uniform-tail array's last row, converted once.
  type NumArray = { rows: number; cols: number; data: number[][]; start: number; tail: number[] };

  function toNumber(cell: CellValue): number | SpreadsheetError {
    if (cell === null || cell === "" || typeof cell === "string" || typeof cell === "boolean") return 0;
    if (isError(cell)) return cell;
    const n = coerceScalarToNumeric(cell, ctx.numeric);
    return isError(n) ? n : ctx.numeric.toApproxNumber(n);
  }

  function resolveToNumArray(arg: ASTNode): NumArray | SpreadsheetError {
    const value = evaluateAggregateArgument(arg, ctx, evaluate);
    if (isError(value)) return value;
    if (isMultiAreaReferenceValue(value)) return new SpreadsheetError(ErrorType.VALUE);

    if (isReferenceValue(value) || isArrayValue(value)) {
      // Distinct rows: a uniform array's own, a reference's up to the host's extent, else all.
      const uniform = uniformRows(value);
      const values: readonly (readonly CellValue[])[] = uniform ? uniform.rows
        : isReferenceValue(value) ? readReferencePrefix(value, ctx.getRangeExtent?.bind(ctx)) : value.values;
      const start = uniform ? uniform.start
        : Math.min(value.height, values.length, isReferenceValue(value) ? blankTailStart(values) : values.length);
      const tail = uniform ? uniform.rows[start] : undefined;
      // Row-major like a full scan: the first error of the prefix, then of the tail row.
      const convert = (row: readonly CellValue[] | undefined) => {
        const numbers: number[] = [];
        for (let c = 0; c < value.width; c++) {
          const n = toNumber(row?.[c] ?? null);
          if (isError(n)) return n;
          numbers.push(n);
        }
        return numbers;
      };
      const data: number[][] = [];
      for (let r = 0; r < start; r++) {
        const row = convert(values[r]);
        if (isError(row)) return row;
        data.push(row);
      }
      const tailNumbers = start < value.height ? convert(tail) : [];
      if (isError(tailNumbers)) return tailNumbers;
      return { rows: value.height, cols: value.width, data, start, tail: tailNumbers };
    }

    // scalar treated as 1x1
    if (value === null || value === "" || typeof value === "string" || typeof value === "boolean") {
      return { rows: 1, cols: 1, data: [[0]], start: 1, tail: [] };
    }
    const n = coerceToNumeric(value, ctx.numeric);
    if (isError(n)) return n;
    return { rows: 1, cols: 1, data: [[ctx.numeric.toApproxNumber(n)]], start: 1, tail: [] };
  }

  const arrays: NumArray[] = [];
  for (const arg of args) {
    const resolved = resolveToNumArray(arg);
    if (isError(resolved)) return resolved;
    arrays.push(resolved);
  }

  // All arrays must have the same shape
  const { rows, cols } = arrays[0];
  for (const arr of arrays) {
    if (arr.rows !== rows || arr.cols !== cols) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
  }

  const tailStart = Math.max(...arrays.map(arr => arr.start));
  let sum = 0;
  for (let r = 0; r < tailStart; r++) {
    for (let c = 0; c < cols; c++) {
      let product = 1;
      for (const arr of arrays) {
        product *= r < arr.start ? arr.data[r][c] : arr.tail[c];
      }
      sum += product;
    }
  }
  // Every later row has the same products: add them one by one, as a full scan would
  // (floating-point addition is not associative), unless they are all 0. Integer partial sums
  // that stay below 2^53 are exact in any order, so those are multiplied.
  const tailProducts = Array.from({ length: cols }, (_, c) => arrays.reduce((product, arr) => product * arr.tail[c], 1));
  const tailRows = rows - tailStart;
  if (tailProducts.some(product => product !== 0)) {
    const magnitude = Math.abs(sum) + tailRows * tailProducts.reduce((total, product) => total + Math.abs(product), 0);
    if (Number.isInteger(sum) && tailProducts.every(Number.isInteger) && magnitude <= Number.MAX_SAFE_INTEGER)
      sum += tailRows * tailProducts.reduce((total, product) => total + product, 0);
    else for (let r = tailStart; r < rows; r++) for (let c = 0; c < cols; c++) sum += tailProducts[c];
  }

  return ctx.numeric.fromNumber(sum);
}

/**
 * PERCENTOF(data_subset, data_all) = SUM(data_subset) / SUM(data_all).
 * Zero denominator → #DIV/0!.
 */
function percentOfAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

  const subsetNums = collectNumbersForAggregate([args[0]], ctx, evaluate);
  if (isError(subsetNums)) return subsetNums;
  const allNums = collectNumbersForAggregate([args[1]], ctx, evaluate);
  if (isError(allNums)) return allNums;

  const subsetSum = sumNumbers(subsetNums, ctx);
  const allSum = sumNumbers(allNums, ctx);

  const allSumNum = ctx.numeric.toApproxNumber(allSum);
  if (allSumNum === 0) return new SpreadsheetError(ErrorType.DIV0);

  return ctx.numeric.div(subsetSum, allSum);
}

export const AGGREGATE_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "sum",
    canonicalName: "SUM",
    category: "math",
    impl: (args, ctx, evaluate) => sumAggregate(args, ctx, evaluate),
  },
  {
    id: "sumif",
    canonicalName: "SUMIF",
    category: "math",
    impl: sumIfAggregate,
  },
  {
    id: "sumifs",
    canonicalName: "SUMIFS",
    category: "math",
    impl: sumIfsAggregate,
  },
  {
    id: "average",
    canonicalName: "AVERAGE",
    category: "statistical",
    impl: (args, ctx, evaluate) => averageAggregate(args, ctx, evaluate),
  },
  {
    id: "averageif",
    canonicalName: "AVERAGEIF",
    category: "statistical",
    impl: averageIfAggregate,
  },
  {
    id: "averageifs",
    canonicalName: "AVERAGEIFS",
    category: "statistical",
    impl: averageIfsAggregate,
  },
  {
    id: "min",
    canonicalName: "MIN",
    category: "statistical",
    impl: (args, ctx, evaluate) => minAggregate(args, ctx, evaluate),
  },
  {
    id: "max",
    canonicalName: "MAX",
    category: "statistical",
    impl: (args, ctx, evaluate) => maxAggregate(args, ctx, evaluate),
  },
  {
    id: "count",
    canonicalName: "COUNT",
    category: "statistical",
    impl: (args, ctx, evaluate) => countAggregate(args, ctx, evaluate),
  },
  {
    id: "countif",
    canonicalName: "COUNTIF",
    category: "statistical",
    impl: countIfAggregate,
  },
  {
    id: "countifs",
    canonicalName: "COUNTIFS",
    category: "statistical",
    impl: countIfsAggregate,
  },
  {
    id: "counta",
    canonicalName: "COUNTA",
    category: "statistical",
    impl: (args, ctx, evaluate) => countAAggregate(args, ctx, evaluate),
  },
  {
    id: "countblank",
    canonicalName: "COUNTBLANK",
    category: "statistical",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      let count = 0;
      const error = visitArgumentValues(args, ctx, evaluate, (_arg, value) => {
        if (value === null || value === "") count += 1;
      }, {blankTail: cells => {count += cells;}});
      if (error) return error;
      return ctx.numeric.fromNumber(count);
    },
  },
  {
    id: "subtotal",
    canonicalName: "SUBTOTAL",
    category: "math",
    impl: subtotalAggregate,
  },
  {
    id: "aggregate",
    canonicalName: "AGGREGATE",
    category: "math",
    impl: aggregateAggregate,
  },
  {
    id: "product",
    canonicalName: "PRODUCT",
    category: "math",
    impl: (args, ctx, evaluate) => productAggregate(args, ctx, evaluate),
  },
  {
    id: "averagea",
    canonicalName: "AVERAGEA",
    category: "statistical",
    impl: averageAAggregate,
  },
  {
    id: "maxa",
    canonicalName: "MAXA",
    category: "statistical",
    impl: maxAAggregate,
  },
  {
    id: "mina",
    canonicalName: "MINA",
    category: "statistical",
    impl: minAAggregate,
  },
  {
    id: "maxifs",
    canonicalName: "MAXIFS",
    category: "statistical",
    impl: maxIfsAggregate,
  },
  {
    id: "minifs",
    canonicalName: "MINIFS",
    category: "statistical",
    impl: minIfsAggregate,
  },
  {
    id: "median",
    canonicalName: "MEDIAN",
    category: "statistical",
    impl: (args, ctx, evaluate) => medianAggregate(args, ctx, evaluate),
  },
  defineCollectedVectorizedAggregateFunction(
    {
      id: "large",
      canonicalName: "LARGE",
      category: "statistical",
      parameters: [{ kind: "count" }],
    },
    (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const nums = collectNumbersForAggregate([args[0]], ctx, evaluate);
      if (isError(nums)) return nums;
      const sorted = nums
        .map((n) => ctx.numeric.toApproxNumber(n))
        .sort((a, b) => a - b);
      return {
        collected: sorted,
        liftedArgs: [args[1]],
      };
    },
    (sorted, [k], ctx) => {
      const count = k as number;
      if (count < 1 || count > sorted.length) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(sorted[sorted.length - count]!);
    },
  ),
  defineCollectedVectorizedAggregateFunction(
    {
      id: "small",
      canonicalName: "SMALL",
      category: "statistical",
      parameters: [{ kind: "count" }],
    },
    (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const nums = collectNumbersForAggregate([args[0]], ctx, evaluate);
      if (isError(nums)) return nums;
      const sorted = nums
        .map((n) => ctx.numeric.toApproxNumber(n))
        .sort((a, b) => a - b);
      return {
        collected: sorted,
        liftedArgs: [args[1]],
      };
    },
    (sorted, [k], ctx) => {
      const count = k as number;
      if (count < 1 || count > sorted.length) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(sorted[count - 1]!);
    },
  ),
  {
    id: "mode",
    canonicalName: "MODE",
    category: "statistical",
    impl: modeAggregate,
  },
  {
    id: "mode.sngl",
    canonicalName: "MODE.SNGL",
    category: "statistical",
    impl: modeAggregate,
  },
  {
    id: "rank",
    canonicalName: "RANK",
    category: "statistical",
    impl: rankEqAggregate,
  },
  {
    id: "rank.eq",
    canonicalName: "RANK.EQ",
    category: "statistical",
    impl: rankEqAggregate,
  },
  {
    id: "rank.avg",
    canonicalName: "RANK.AVG",
    category: "statistical",
    impl: rankAvgAggregate,
  },
  {
    id: "sumproduct",
    canonicalName: "SUMPRODUCT",
    category: "math",
    impl: sumProductAggregate,
  },
  {
    id: "percentof",
    canonicalName: "PERCENTOF",
    category: "statistical",
    impl: percentOfAggregate,
  },
];
