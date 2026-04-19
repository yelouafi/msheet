import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError, type ErrorType as SpreadsheetErrorType } from "../../core/errors";
import { getCountArg, sumNumbers } from "./shared";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
  coerceToText,
} from "../coercion";
import { isNumericValue, parseNumericInputWithSeparators } from "../../numeric";
import { parseTemporalInput } from "../../temporal";
import { resolveBooleanLiteral } from "../localization";
import {
  createReferenceValue,
  isArrayValue,
  isReferenceValue,
  type FormulaResult,
  type FormulaReferenceValue,
} from "../reference-value";

type AggregateEvalContext = Parameters<NonNullable<FormulaFunctionDefinition["impl"]>>[1];
type AggregateEvaluate = (
  node: ASTNode,
  ctx: AggregateEvalContext,
) => FormulaResult;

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
  values: CellValue[][];
}

type AggregateTraversalOptions = {
  ignoreErrors?: boolean;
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

function resolveReferenceValue(
  arg: ASTNode,
  ctx: AggregateEvalContext,
  evaluate?: AggregateEvaluate,
): FormulaReferenceValue | SpreadsheetError | null {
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

  if (arg.type === "cellRef") {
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
  return isReferenceValue(value) ? value : null;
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

    const reference = resolveReferenceValue(arg, ctx, evaluate);
    if (isError(reference)) {
      if (options.ignoreErrors) continue;
      const error = visit(arg, reference, { fromReference: false });
      if (error) return error;
      continue;
    }

    if (reference) {
      for (let rowIndex = 0; rowIndex < reference.height; rowIndex += 1) {
        for (let colIndex = 0; colIndex < reference.width; colIndex += 1) {
          if (
            options.ignoreNestedAggregates
            && isNestedAggregateCell(
              reference.sheet,
              reference.startRow + rowIndex,
              reference.startCol + colIndex,
              ctx,
            )
          ) {
            continue;
          }
          const value = reference.values[rowIndex]?.[colIndex] ?? null;
          if (options.ignoreErrors && isError(value)) continue;
          const error = visit(arg, value, {
            fromReference: true,
            sheet: reference.sheet,
            row: reference.startRow + rowIndex,
            col: reference.startCol + colIndex,
          });
          if (error) return error;
        }
      }
      continue;
    }

    const value = evaluate(arg, ctx);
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
      const numeric = coerceScalarToNumeric(value, ctx.numeric);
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
        const numeric = coerceScalarToNumeric(value, ctx.numeric);
        if (isError(numeric)) return;
        numbers.push(numeric);
      } else {
        // SUM / MIN / MAX / PRODUCT: coerce direct booleans and text numerals.
        const numeric = coerceToNumeric(value, ctx.numeric);
        if (isError(numeric)) return numeric;
        numbers.push(numeric);
      }
    }
  }, options);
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
  return {
    ref,
    values: ctx.getRangeValues(
      ref.sheet,
      ref.startRow,
      ref.startCol,
      ref.startRow + ref.height - 1,
      ref.startCol + ref.width - 1,
    ),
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
      rawOperand: String(criteria),
    };
  }

  if (isNumericValue(criteria)) {
    const value = ctx.numeric.toApproxNumber(criteria);
    return {
      operator: "=",
      kind: "number",
      value,
      rawOperand: ctx.numeric.toCanonicalString(criteria),
    };
  }

  return parseCriteriaString(coerceToText(criteria, ctx.numeric), ctx);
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
  switch (spec.kind) {
    case "number": {
      // Excel: blank (null) cells in criteria ranges are treated as 0 for
      // numeric comparisons (documented for AVERAGEIFS, COUNTIFS, etc.).
      if (value === null) {
        return compareNumbers(spec.operator, 0, spec.value);
      }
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
      if (typeof value === "boolean") {
        return compareText(
          spec.operator,
          value ? "TRUE" : "FALSE",
          spec.value ? "TRUE" : "FALSE",
        );
      }
      if (spec.operator === "=" || spec.operator === "<>") {
        return compareText(
          spec.operator,
          getComparableText(value, ctx),
          spec.value ? "TRUE" : "FALSE",
        );
      }
      return false;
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
        const matched = spec.wildcard.test(comparableText);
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
  if (value === null || value === "") return total;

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
  }, options);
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
  }, options);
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
    case 9:
      return sumAggregate(dataArgs, ctx, evaluate, options);
    case 12:
      return medianAggregate(dataArgs, ctx, evaluate, options);
    case 14: {
      if (k === null) return new SpreadsheetError(ErrorType.VALUE);
      return largeAggregate(dataArgs, k, ctx, evaluate, options);
    }
    default:
      return new SpreadsheetError(ErrorType.VALUE);
  }
}

// Function numbers that require an additional k argument (e.g. LARGE, SMALL).
const K_ARG_FUNCTION_NUMS = new Set([14, 15]);

function subtotalAggregate(
  args: ASTNode[],
  ctx: AggregateEvalContext,
  evaluate: AggregateEvaluate,
): CellValue {
  if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);
  const functionNum = getCountArg(evaluate(args[0], ctx), ctx);
  if (isError(functionNum)) return functionNum;
  const normalizedFunctionNum = functionNum >= 100 ? functionNum - 100 : functionNum;
  return applyAggregateByCode(normalizedFunctionNum, args.slice(1), null, ctx, evaluate, {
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

  const traversalOptions: AggregateTraversalOptions = {
    ignoreErrors: option === 2 || option === 3 || option === 6 || option === 7,
    ignoreNestedAggregates: option >= 0 && option <= 3,
  };

  // k-arg functions: the last argument after the data range(s) is the rank k.
  if (K_ARG_FUNCTION_NUMS.has(functionNum)) {
    // Expect at least 4 args: function_num, option, ref, k
    if (args.length < 4) return new SpreadsheetError(ErrorType.VALUE);
    const kValue = getCountArg(evaluate(args[args.length - 1], ctx), ctx);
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

  let count = 0;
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
  for (let row = 0; row < criteriaRange.ref.height; row++) {
    for (let col = 0; col < criteriaRange.ref.width; col++) {
      if (!matchesCriteria(criteriaRange.values[row][col], spec, ctx)) continue;
      const nextTotal = addMatchedValue(total, resultRange.values[row][col], ctx);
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

  for (let row = 0; row < criteriaRange.ref.height; row++) {
    for (let col = 0; col < criteriaRange.ref.width; col++) {
      if (!matchesCriteria(criteriaRange.values[row][col], spec, ctx)) continue;
      const candidate = resultRange.values[row][col];
      if (isError(candidate)) return candidate;
      if (candidate === null || candidate === "") continue;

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
      spec: buildCriteriaSpec(evaluate(args[index + 1], ctx), ctx),
    });
  }

  let count = 0;
  for (let row = 0; row < range.ref.height; row++) {
    for (let col = 0; col < range.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(pair.range.values[row][col], pair.spec, ctx)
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
      spec: buildCriteriaSpec(evaluate(args[index + 1], ctx), ctx),
    });
  }

  let total = ctx.numeric.fromNumber(0);
  for (let row = 0; row < sumRange.ref.height; row++) {
    for (let col = 0; col < sumRange.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(pair.range.values[row][col], pair.spec, ctx)
      );
      if (!matchesAll) continue;
      const nextTotal = addMatchedValue(total, sumRange.values[row][col], ctx);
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
      spec: buildCriteriaSpec(evaluate(args[index + 1], ctx), ctx),
    });
  }

  let total = ctx.numeric.fromNumber(0);
  let count = 0;
  for (let row = 0; row < averageRange.ref.height; row++) {
    for (let col = 0; col < averageRange.ref.width; col++) {
      const matchesAll = criteriaPairs.every((pair) =>
        matchesCriteria(pair.range.values[row][col], pair.spec, ctx)
      );
      if (!matchesAll) continue;

      const candidate = averageRange.values[row][col];
      if (isError(candidate)) return candidate;
      if (candidate === null || candidate === "") continue;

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

export const AGGREGATE_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "sum",
    canonicalName: "SUM",
    category: "math",
    localizedNames: {
      en: ["SUM"],
      fr: ["SOMME"],
    },
    impl: (args, ctx, evaluate) => sumAggregate(args, ctx, evaluate),
  },
  {
    id: "sumif",
    canonicalName: "SUMIF",
    category: "math",
    localizedNames: {
      en: ["SUMIF"],
      fr: ["SOMME.SI"],
    },
    impl: sumIfAggregate,
  },
  {
    id: "sumifs",
    canonicalName: "SUMIFS",
    category: "math",
    localizedNames: {
      en: ["SUMIFS"],
      fr: ["SOMME.SI.ENS"],
    },
    impl: sumIfsAggregate,
  },
  {
    id: "average",
    canonicalName: "AVERAGE",
    category: "statistical",
    aliases: ["AVG"],
    localizedNames: {
      en: ["AVERAGE"],
      fr: ["MOYENNE"],
    },
    impl: (args, ctx, evaluate) => averageAggregate(args, ctx, evaluate),
  },
  {
    id: "averageif",
    canonicalName: "AVERAGEIF",
    category: "statistical",
    localizedNames: {
      en: ["AVERAGEIF"],
      fr: ["MOYENNE.SI"],
    },
    impl: averageIfAggregate,
  },
  {
    id: "averageifs",
    canonicalName: "AVERAGEIFS",
    category: "statistical",
    localizedNames: {
      en: ["AVERAGEIFS"],
      fr: ["MOYENNE.SI.ENS"],
    },
    impl: averageIfsAggregate,
  },
  {
    id: "min",
    canonicalName: "MIN",
    category: "statistical",
    localizedNames: {
      en: ["MIN"],
      fr: ["MIN"],
    },
    impl: (args, ctx, evaluate) => minAggregate(args, ctx, evaluate),
  },
  {
    id: "max",
    canonicalName: "MAX",
    category: "statistical",
    localizedNames: {
      en: ["MAX"],
      fr: ["MAX"],
    },
    impl: (args, ctx, evaluate) => maxAggregate(args, ctx, evaluate),
  },
  {
    id: "count",
    canonicalName: "COUNT",
    category: "statistical",
    localizedNames: {
      en: ["COUNT"],
      fr: ["NB"],
    },
    impl: (args, ctx, evaluate) => countAggregate(args, ctx, evaluate),
  },
  {
    id: "countif",
    canonicalName: "COUNTIF",
    category: "statistical",
    localizedNames: {
      en: ["COUNTIF"],
      fr: ["NB.SI"],
    },
    impl: countIfAggregate,
  },
  {
    id: "countifs",
    canonicalName: "COUNTIFS",
    category: "statistical",
    localizedNames: {
      en: ["COUNTIFS"],
      fr: ["NB.SI.ENS"],
    },
    impl: countIfsAggregate,
  },
  {
    id: "counta",
    canonicalName: "COUNTA",
    category: "statistical",
    localizedNames: {
      en: ["COUNTA"],
      fr: ["NBVAL"],
    },
    impl: (args, ctx, evaluate) => countAAggregate(args, ctx, evaluate),
  },
  {
    id: "countblank",
    canonicalName: "COUNTBLANK",
    category: "statistical",
    localizedNames: {
      en: ["COUNTBLANK"],
      fr: ["NB.VIDE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      let count = 0;
      const error = visitArgumentValues(args, ctx, evaluate, (_arg, value) => {
        if (value === null || value === "") count += 1;
      });
      if (error) return error;
      return ctx.numeric.fromNumber(count);
    },
  },
  {
    id: "subtotal",
    canonicalName: "SUBTOTAL",
    category: "math",
    localizedNames: {
      en: ["SUBTOTAL"],
      fr: ["SOUS.TOTAL"],
    },
    impl: subtotalAggregate,
  },
  {
    id: "aggregate",
    canonicalName: "AGGREGATE",
    category: "math",
    localizedNames: {
      en: ["AGGREGATE"],
      fr: ["AGREGAT"],
    },
    impl: aggregateAggregate,
  },
  {
    id: "product",
    canonicalName: "PRODUCT",
    category: "math",
    localizedNames: {
      en: ["PRODUCT"],
      fr: ["PRODUIT"],
    },
    impl: (args, ctx, evaluate) => productAggregate(args, ctx, evaluate),
  },
];
