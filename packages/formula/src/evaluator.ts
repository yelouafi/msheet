import {isCellCoordinate} from "@msheet/core/cell-address";
import type { ASTNode } from "./ast";
import type { CellRef, CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import type { EvalContext } from "./eval-context";
import { executeFormulaFunction } from "./function-runner";
import { liftBinary } from "./array-lifting";
import { extractLambdaDefinition, invokeLambda } from "./lambda";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
} from "./coercion";
import {
  createArrayValue,
  createMultiAreaReferenceValue,
  createReferenceValue,
  isArrayLikeValue,
  isReferenceValue,
  isMultiAreaReferenceValue,
  type FormulaReferenceValue,
  type FormulaResult,
} from "./reference-value";

function createReferenceFromCellRef(ref: CellRef, ctx: EvalContext) {
  if (!isCellCoordinate(ref.row, ref.col)) return new SpreadsheetError(ErrorType.REF);
  const sheet = ref.sheet ?? ctx.currentSheet;
  return createReferenceValue({
    sheet,
    startRow: ref.row,
    startCol: ref.col,
    height: 1,
    width: 1,
    values: ctx.getRangeValues(sheet, ref.row, ref.col, ref.row, ref.col),
  });
}

function createReferenceFromRange(start: CellRef, end: CellRef, ctx: EvalContext) {
  if (!isCellCoordinate(start.row, start.col) || !isCellCoordinate(end.row, end.col)) return new SpreadsheetError(ErrorType.REF);
  const sheet = start.sheet ?? end.sheet ?? ctx.currentSheet;
  const startRow = Math.min(start.row, end.row), endRow = Math.max(start.row, end.row);
  const startCol = Math.min(start.col, end.col), endCol = Math.max(start.col, end.col);
  return createReferenceValue({sheet, startRow, startCol,
    height: endRow - startRow + 1, width: endCol - startCol + 1,
    values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol)});
}

function resolveReferenceEndpoint(
  node: ASTNode,
  ctx: EvalContext,
): ReturnType<typeof createReferenceValue> | SpreadsheetError {
  if (node.type === "cellRef") {
    return createReferenceFromCellRef(node.ref, ctx);
  }

  if (node.type === "range") {
    return createReferenceFromRange(node.start, node.end, ctx);
  }

  const value = evaluate(node, ctx);
  return isReferenceValue(value)
    ? value
    : new SpreadsheetError(ErrorType.VALUE);
}

export function evaluate(node: ASTNode, ctx: EvalContext): FormulaResult {
  try {
    ctx.resources?.step?.();
    switch (node.type) {
      case "number":
        return ctx.numeric.parseFormulaLiteral(node.literal)
          ?? new SpreadsheetError(ErrorType.VALUE);

      case "string":
        return node.value;

      case "boolean":
        return node.value;

      case "error":
        return new SpreadsheetError(node.errorType);

      case "omitted":
        return new SpreadsheetError(ErrorType.VALUE);

      case "name":
      {
        const normalized = node.name.trim().toUpperCase();
        const value = node.qualifier ? undefined : ctx.names?.[normalized];
        if (value !== undefined) return value;
        const resolved = ctx.resolveDefinedName?.(normalized, node.qualifier);
        return resolved === undefined
          ? new SpreadsheetError(ErrorType.NAME, `Unknown name: ${node.name}`)
          : resolved;
      }

      case "structuredReference":
        return ctx.resolveStructuredReference?.(node)
          ?? new SpreadsheetError(ErrorType.REF);

      case "cellRef": {
        if (!isCellCoordinate(node.ref.row, node.ref.col)) return new SpreadsheetError(ErrorType.REF);
        const sheet = node.ref.sheet ?? ctx.currentSheet;
        return ctx.getCellValue(sheet, node.ref.row, node.ref.col);
      }

      case "range":
        return createReferenceFromRange(node.start, node.end, ctx);

      case "referenceRange": {
        const start = createReferenceFromCellRef(node.start, ctx);
        if (isError(start)) return start;
        const end = resolveReferenceEndpoint(node.end, ctx);
        if (isError(end)) return end;
        if (start.sheet !== end.sheet) return new SpreadsheetError(ErrorType.VALUE);

        const endRow = end.startRow + end.height - 1;
        const endCol = end.startCol + end.width - 1;
        const startRow = Math.min(start.startRow, endRow);
        const lastRow = Math.max(start.startRow, endRow);
        const startCol = Math.min(start.startCol, endCol);
        const lastCol = Math.max(start.startCol, endCol);
        return createReferenceValue({
          sheet: start.sheet,
          startRow,
          startCol,
          height: (lastRow - startRow) + 1,
          width: (lastCol - startCol) + 1,
          values: ctx.getRangeValues(start.sheet, startRow, startCol, lastRow, lastCol),
        });
      }

      case "unaryOp": {
        return evaluateUnaryResult(node.op, evaluate(node.operand, ctx), ctx);
      }

      case "postfixOp": {
        return evaluatePostfixResult(evaluate(node.operand, ctx), ctx);
      }

      case "binaryOp":
        return evaluateBinaryOp(node.op, node.left, node.right, ctx);

      case "functionCall": {
        const registry = ctx.functionRegistry;
        const definition = registry?.getFunctionDefinition(node.functionId)
          ?? registry?.resolveFunctionDefinition(node.sourceName);
        if (!definition) {
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        }
        return executeFormulaFunction(definition, node.args, ctx, evaluate);
      }

      case "call": {
        const resolved = node.callee.type === "name"
          ? ctx.resolveDefinedNameExpression?.(node.callee.name, node.callee.qualifier)
          : undefined;
        if (node.callee.type === "name" && !resolved) {
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.callee.name}`);
        }
        const lambda = extractLambdaDefinition(resolved?.node ?? node.callee);
        if (lambda === null) return new SpreadsheetError(ErrorType.VALUE);
        if (isError(lambda)) return lambda;

        const args: FormulaResult[] = [];
        for (const arg of node.args) {
          const value = evaluate(arg, ctx);
          if (isError(value)) return value;
          args.push(value);
        }
        const invocationContext = resolved ? Object.create(ctx) as EvalContext : ctx;
        if (resolved?.currentSheet) invocationContext.currentSheet = resolved.currentSheet;
        if (resolved?.currentCell) invocationContext.currentCell = resolved.currentCell;
        return invokeLambda(lambda, args, invocationContext, evaluate);
      }

      case "arrayConstant": {
        ctx.resources?.reserveArray?.(node.rows.length, node.rows[0]?.length ?? 0);
        const values: CellValue[][] = node.rows.map((row) =>
          row.map((element) => {
            const result = evaluate(element, ctx);
            if (isArrayLikeValue(result)) {
              return new SpreadsheetError(ErrorType.VALUE);
            }
            return result as CellValue;
          }),
        );
        const height = values.length;
        const width = height > 0 ? values[0].length : 0;
        return createArrayValue({ height, width, values });
      }

      case "union": {
        const areas: FormulaReferenceValue[] = [];
        for (const area of node.areas) {
          const result = area.type === "cellRef"
            ? createReferenceFromCellRef(area.ref, ctx)
            : evaluate(area, ctx);
          if (isError(result)) return result;
          if (isReferenceValue(result)) areas.push(result);
          else if (isMultiAreaReferenceValue(result)) areas.push(...result.areas);
          else return new SpreadsheetError(ErrorType.VALUE);
        }
        return createMultiAreaReferenceValue(areas);
      }
    }
  } catch {
    return new SpreadsheetError(ErrorType.VALUE);
  }
}

function evaluateBinaryOp(
  op: string,
  leftNode: ASTNode,
  rightNode: ASTNode,
  ctx: EvalContext,
): FormulaResult {
  const left = evaluate(leftNode, ctx);
  if (isError(left)) return left;
  const right = evaluate(rightNode, ctx);
  if (isError(right)) return right;

  return evaluateBinaryResult(op, left, right, ctx);
}

function evaluateUnaryResult(op: string, operand: FormulaResult, ctx: EvalContext): FormulaResult {
  if (isError(operand)) return operand;
  const num = coerceToNumeric(operand, ctx.numeric);
  if (isError(num)) return num;
  return op === "-" ? ctx.numeric.mul(ctx.numeric.fromNumber(-1), num) : num;
}

function evaluatePostfixResult(operand: FormulaResult, ctx: EvalContext): FormulaResult {
  if (isError(operand)) return operand;
  const num = coerceToNumeric(operand, ctx.numeric);
  if (isError(num)) return num;
  return ctx.numeric.div(num, ctx.numeric.fromNumber(100));
}

function evaluateBinaryResult(op: string, left: FormulaResult, right: FormulaResult, ctx: EvalContext): FormulaResult {

  if (op === ">" || op === "<" || op === ">=" || op === "<=" || op === "=" || op === "<>") {
    return compareValues(op, left, right, ctx);
  }

  if (op === "&" || op === "+" || op === "-" || op === "*" || op === "/" || op === "^") {
    return evaluateLiftedBinaryOp(op, left, right, ctx);
  }

  return new SpreadsheetError(ErrorType.VALUE);
}

/** Shared executable syntax. Numeric/string fields address a program's parameter
 * channels; reference coordinates are parameters too. No cell owns a node tree. */
export type ScalarInstruction =
  | {readonly type: "number"; readonly literal: number}
  | {readonly type: "string"; readonly value: number}
  | {readonly type: "boolean"; readonly value: boolean}
  | {readonly type: "error"; readonly errorType: ErrorType}
  | {readonly type: "cellRef"; readonly row: number; readonly col: number; readonly sheet: string | undefined}
  | {readonly type: "range"; readonly startRow: number; readonly startCol: number; readonly endRow: number; readonly endCol: number; readonly sheet: string | undefined}
  | {readonly type: "unaryOp"; readonly op: "+" | "-"; readonly operand: ScalarInstruction}
  | {readonly type: "postfixOp"; readonly operand: ScalarInstruction}
  | {readonly type: "binaryOp"; readonly op: string; readonly left: ScalarInstruction; readonly right: ScalarInstruction}
  | {readonly type: "functionCall"; readonly functionId: string; readonly sourceName: string; readonly args: readonly ScalarInstruction[]};

export interface ScalarParameters {
  readonly numbers: ArrayLike<number>;
  readonly texts: readonly string[];
  readonly numberStart: number;
  readonly textStart: number;
}

export type ScalarExecutable = (parameters: ScalarParameters, ctx: EvalContext) => FormulaResult;

function chargedScalarNode(execute: ScalarExecutable): ScalarExecutable {
  return (parameters, ctx) => {
    try {
      ctx.resources?.step?.();
      return execute(parameters, ctx);
    } catch {return new SpreadsheetError(ErrorType.VALUE);}
  };
}

function scalarRange(node: Extract<ScalarInstruction, {type: "range"}>, parameters: ScalarParameters, ctx: EvalContext) {
  const startRow = parameters.numbers[parameters.numberStart + node.startRow];
  const startCol = parameters.numbers[parameters.numberStart + node.startCol];
  const endRow = parameters.numbers[parameters.numberStart + node.endRow];
  const endCol = parameters.numbers[parameters.numberStart + node.endCol];
  if (!isCellCoordinate(startRow, startCol) || !isCellCoordinate(endRow, endCol)) return new SpreadsheetError(ErrorType.REF);
  return {sheet: node.sheet ?? ctx.currentSheet,
    startRow: Math.min(startRow, endRow), startCol: Math.min(startCol, endCol),
    endRow: Math.max(startRow, endRow), endCol: Math.max(startCol, endCol)};
}

function scalarRangeValue(node: Extract<ScalarInstruction, {type: "range"}>, parameters: ScalarParameters, ctx: EvalContext): FormulaResult {
  const range = scalarRange(node, parameters, ctx);
  if (isError(range)) return range;
  return createReferenceValue({sheet: range.sheet, startRow: range.startRow, startCol: range.startCol,
    height: range.endRow - range.startRow + 1, width: range.endCol - range.startCol + 1,
    values: ctx.getRangeValues(range.sheet, range.startRow, range.startCol, range.endRow, range.endCol)});
}

function scalarRangeArgument(node: Extract<ScalarInstruction, {type: "range"}>, parameters: ScalarParameters, ctx: EvalContext) {
  return {
    omitted: false,
    evaluate: () => chargedScalarNode((params, context) => scalarRangeValue(node, params, context))(parameters, ctx),
    visitRange: (visit: (value: CellValue) => void) => {
      const range = scalarRange(node, parameters, ctx);
      if (isError(range)) return range;
      if (ctx.visitRangeValues) ctx.visitRangeValues(range.sheet, range.startRow, range.startCol, range.endRow, range.endCol, visit);
      else for (const row of ctx.getRangeValues(range.sheet, range.startRow, range.startCol, range.endRow, range.endCol))
        for (const value of row) visit(value);
    },
  };
}

/** Select the node operation once per shared template. Each executable keeps
 * the interpreter's per-node charge and exception boundary. */
export function compileScalarInstructions(node: ScalarInstruction): ScalarExecutable {
  switch (node.type) {
    case "number": return chargedScalarNode((parameters, ctx) => ctx.numeric.parseFormulaLiteral(parameters.texts[parameters.textStart + node.literal])
      ?? new SpreadsheetError(ErrorType.VALUE));
    case "string": return chargedScalarNode(parameters => parameters.texts[parameters.textStart + node.value]);
    case "boolean": return chargedScalarNode(() => node.value);
    case "error": return chargedScalarNode(() => new SpreadsheetError(node.errorType));
    case "cellRef": return chargedScalarNode((parameters, ctx) => {
      const row = parameters.numbers[parameters.numberStart + node.row], col = parameters.numbers[parameters.numberStart + node.col];
      return isCellCoordinate(row, col) ? ctx.getCellValue(node.sheet ?? ctx.currentSheet, row, col) : new SpreadsheetError(ErrorType.REF);
    });
    case "range": return chargedScalarNode((parameters, ctx) => scalarRangeValue(node, parameters, ctx));
    case "unaryOp": {
      const child = compileScalarInstructions(node.operand);
      return chargedScalarNode((parameters, ctx) => evaluateUnaryResult(node.op, child(parameters, ctx), ctx));
    }
    case "postfixOp": {
      const child = compileScalarInstructions(node.operand);
      return chargedScalarNode((parameters, ctx) => evaluatePostfixResult(child(parameters, ctx), ctx));
    }
    case "binaryOp": {
      const left = compileScalarInstructions(node.left), right = compileScalarInstructions(node.right);
      return chargedScalarNode((parameters, ctx) => {
        const l = left(parameters, ctx);
        if (isError(l)) return l;
        const r = right(parameters, ctx);
        return isError(r) ? r : evaluateBinaryResult(node.op, l, r, ctx);
      });
    }
    case "functionCall": {
      const args = node.args.map(arg => arg.type === "range" ? arg : compileScalarInstructions(arg));
      return chargedScalarNode((parameters, ctx) => {
        const registry = ctx.functionRegistry;
        const definition = registry?.getFunctionDefinition(node.functionId)
          ?? registry?.resolveFunctionDefinition(node.sourceName);
        if (!definition?.compiledCall || (node.args.some(arg => arg.type === "range") && !definition.compiledCall.acceptsRangeArguments))
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        return definition.compiledCall.execute(args.map(arg => typeof arg === "function"
          ? {omitted: false, evaluate: () => arg(parameters, ctx)} : scalarRangeArgument(arg, parameters, ctx)), ctx);
      });
    }
  }
}

/** Same operation semantics, node charges, exception boundaries and left-first
 * reads as evaluate(). Scalar describes syntax, not the values references return. */
export function evaluateScalarInstructions(node: ScalarInstruction, parameters: ScalarParameters, ctx: EvalContext): FormulaResult {
  try {
    ctx.resources?.step?.();
    switch (node.type) {
      case "number": return ctx.numeric.parseFormulaLiteral(parameters.texts[parameters.textStart + node.literal])
        ?? new SpreadsheetError(ErrorType.VALUE);
      case "string": return parameters.texts[parameters.textStart + node.value];
      case "boolean": return node.value;
      case "error": return new SpreadsheetError(node.errorType);
      case "cellRef": {
        const row = parameters.numbers[parameters.numberStart + node.row], col = parameters.numbers[parameters.numberStart + node.col];
        return isCellCoordinate(row, col) ? ctx.getCellValue(node.sheet ?? ctx.currentSheet, row, col) : new SpreadsheetError(ErrorType.REF);
      }
      case "range": return scalarRangeValue(node, parameters, ctx);
      case "unaryOp": return evaluateUnaryResult(node.op, evaluateScalarInstructions(node.operand, parameters, ctx), ctx);
      case "postfixOp": return evaluatePostfixResult(evaluateScalarInstructions(node.operand, parameters, ctx), ctx);
      case "binaryOp": {
        const left = evaluateScalarInstructions(node.left, parameters, ctx);
        if (isError(left)) return left;
        const right = evaluateScalarInstructions(node.right, parameters, ctx);
        if (isError(right)) return right;
        return evaluateBinaryResult(node.op, left, right, ctx);
      }
      case "functionCall": {
        const registry = ctx.functionRegistry;
        const definition = registry?.getFunctionDefinition(node.functionId)
          ?? registry?.resolveFunctionDefinition(node.sourceName);
        if (!definition?.compiledCall || (node.args.some(arg => arg.type === "range") && !definition.compiledCall.acceptsRangeArguments))
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        return definition.compiledCall.execute(node.args.map(arg => arg.type === "range"
          ? scalarRangeArgument(arg, parameters, ctx)
          : {omitted: false, evaluate: () => evaluateScalarInstructions(arg, parameters, ctx)}), ctx);
      }
    }
  } catch {return new SpreadsheetError(ErrorType.VALUE);}
}

function compareValues(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): FormulaResult {
  if (!isArrayLikeValue(left) && !isArrayLikeValue(right)) return compareScalarValues(op, left, right, ctx);
  return liftBinary(
    left,
    right,
    (leftValue, rightValue) => compareScalarValues(op, leftValue, rightValue, ctx),
    { resources: ctx.resources },
  );
}

function compareScalarValues(
  op: string,
  left: CellValue,
  right: CellValue,
  ctx: EvalContext,
): boolean {
  let l: string | number;
  let r: string | number;

  if (typeof left === "string" && typeof right === "string") {
    l = left.toLowerCase();
    r = right.toLowerCase();
  } else {
    const ln = coerceScalarToNumeric(left, ctx.numeric);
    const rn = coerceScalarToNumeric(right, ctx.numeric);
    if (isError(ln) || isError(rn)) {
      l = coerceScalarToText(left, ctx.numeric);
      r = coerceScalarToText(right, ctx.numeric);
    } else {
      l = ctx.numeric.toApproxNumber(ln);
      r = ctx.numeric.toApproxNumber(rn);
    }
  }

  switch (op) {
    case ">": return l > r;
    case "<": return l < r;
    case ">=": return l >= r;
    case "<=": return l <= r;
    case "=": return l === r;
    case "<>": return l !== r;
    default: return false;
  }
}

function evaluateLiftedBinaryOp(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): FormulaResult {
  if (!isArrayLikeValue(left) && !isArrayLikeValue(right)) return evaluateScalarBinaryOp(op, left, right, ctx);
  return liftBinary(
    left,
    right,
    (leftValue, rightValue) => evaluateScalarBinaryOp(op, leftValue, rightValue, ctx),
    { resources: ctx.resources },
  );
}

function evaluateScalarBinaryOp(
  op: string,
  left: CellValue,
  right: CellValue,
  ctx: EvalContext,
): CellValue {
  if (op === "&") {
    return coerceScalarToText(left, ctx.numeric) + coerceScalarToText(right, ctx.numeric);
  }

  const l = coerceScalarToNumeric(left, ctx.numeric);
  if (isError(l)) return l;
  const r = coerceScalarToNumeric(right, ctx.numeric);
  if (isError(r)) return r;

  switch (op) {
    case "+": return ctx.numeric.add(l, r);
    case "-": return ctx.numeric.sub(l, r);
    case "*": return ctx.numeric.mul(l, r);
    case "/":
      if (ctx.numeric.isZero(r)) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.div(l, r);
    case "^":
      return ctx.numeric.pow(l, r);
    default:
      return new SpreadsheetError(ErrorType.VALUE);
  }
}
