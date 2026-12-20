import {snapNearZeroSum} from "./near-zero";
import {isCellCoordinate} from "@msheet/core/cell-address";
import type { ASTNode } from "./ast";
import type { CellRef, CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import type { EvalContext } from "./eval-context";
import { isNumericValue } from "@msheet/core/numeric";
import { executeFormulaFunction } from "./function-runner";
import { liftBinary, liftUnary } from "./array-lifting";
import { extractLambdaDefinition, invokeLambda } from "./lambda";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
} from "./coercion";
import {
  formulaValue, formulaResult, type FormulaEvaluationResult,
  createArrayValue,
  createDeferredReferenceValue, createDeferredMultiAreaReferenceValue, selectReferenceCell,
  createUniformTailArrayValue, readReferencePrefix,
  type FormulaReferenceBounds,
  createMultiAreaReferenceValue,
  createReferenceValue,
  isArrayLikeValue,
  isReferenceValue,
  isMultiAreaReferenceValue,
  type FormulaReferenceValue,
  type FormulaResult,
} from "./reference-value";

function referenceFromBounds(bounds: FormulaReferenceBounds, ctx: EvalContext, deferred: boolean) {
  const read = (target: FormulaReferenceBounds) => ctx.getRangeValues(target.sheet, target.startRow, target.startCol,
    target.startRow + target.height - 1, target.startCol + target.width - 1);
  return deferred ? createDeferredReferenceValue(bounds, read) : createReferenceValue({...bounds, values: read(bounds)});
}

function createReferenceFromCellRef(ref: CellRef, ctx: EvalContext, deferred = false) {
  if (!isCellCoordinate(ref.row, ref.col)) return new SpreadsheetError(ErrorType.REF);
  const sheet = ref.sheet ?? ctx.currentSheet;
  return referenceFromBounds({sheet, startRow: ref.row, startCol: ref.col, height: 1, width: 1}, ctx, deferred);
}

function createContiguousRange(startRow: number, startCol: number, startSheet: string | undefined,
  endRow: number, endCol: number, endSheet: string | undefined, ctx: EvalContext, deferred = false) {
  if (!isCellCoordinate(startRow, startCol) || !isCellCoordinate(endRow, endCol)) return new SpreadsheetError(ErrorType.REF);
  const sheet = startSheet ?? endSheet ?? ctx.currentSheet;
  const top = Math.min(startRow, endRow), bottom = Math.max(startRow, endRow);
  const left = Math.min(startCol, endCol), right = Math.max(startCol, endCol);
  return referenceFromBounds({sheet, startRow: top, startCol: left,
    height: bottom - top + 1, width: right - left + 1}, ctx, deferred);
}

/** A direct range operand of an operator (never & or @). When the host reports an extent and can
 * charge tails, rows past it stay one shared blank row; otherwise the eager reference. Same node
 * charge and exception boundary as evaluate(range). */
function readOperatorRange(range: (deferred: boolean) => FormulaReferenceValue | SpreadsheetError, ctx: EvalContext): FormulaResult {
  try {
    ctx.resources?.step?.();
    const lazy = ctx.getRangeExtent !== undefined && ctx.resources?.reserveTail !== undefined;
    const reference = range(lazy);
    if (!lazy || isError(reference) || reference.height * reference.width === 1) return reference;
    const prefix = readReferencePrefix(reference, ctx.getRangeExtent!.bind(ctx));
    if (prefix.length >= reference.height) return reference;
    ctx.resources?.reserveTail?.(reference.height - prefix.length, reference.width);
    const blank = Object.freeze(Array.from({length: reference.width}, () => null)) as CellValue[];
    return createUniformTailArrayValue(reference.height, reference.width, [...prefix, blank], prefix.length);
  } catch {return new SpreadsheetError(ErrorType.VALUE);}
}

function evaluateOperand(node: ASTNode, ctx: EvalContext): FormulaResult {
  return node.type === "range" ? readOperatorRange(deferred => createContiguousRange(node.start.row, node.start.col, node.start.sheet,
    node.end.row, node.end.col, node.end.sheet, ctx, deferred), ctx) : evaluate(node, ctx);
}

function resolveReferenceEndpoint(
  node: ASTNode,
  ctx: EvalContext,
): ReturnType<typeof createReferenceValue> | SpreadsheetError {
  const value = formulaValue(evaluateReferenceResult(node, ctx));
  return isError(value) || isReferenceValue(value)
    ? value
    : new SpreadsheetError(ErrorType.VALUE);
}

/** Preserve identity only when a reference consumer requests it. */
export function evaluateReferenceResult(node: ASTNode, ctx: EvalContext): FormulaEvaluationResult {
  if (node.type === "name") {
    ctx.resources?.step?.();
    const name = node.name.trim().toUpperCase();
    const presented = node.qualifier ? undefined : ctx.resultNames?.[name];
    if (presented !== undefined) return presented;
    const value = node.qualifier ? undefined : ctx.names?.[name];
    if (value !== undefined) return formulaResult(value);
    const resolved = ctx.resolveDefinedName?.(name, node.qualifier, true);
    return formulaResult(resolved === undefined ? new SpreadsheetError(ErrorType.NAME, `Unknown name: ${node.name}`) : resolved);
  }
  if (node.type === "cellRef") {
    ctx.resources?.step?.();
    return formulaResult(createReferenceFromCellRef(node.ref, ctx, true));
  }
  if (node.type === "range" || node.type === "referenceRange" || node.type === "union"
    || node.type === "structuredReference" || (node.type === "postfixOp" && node.op === "#")) {
    ctx.resources?.step?.();
    return formulaResult(node.type === "range"
      ? createContiguousRange(node.start.row, node.start.col, node.start.sheet, node.end.row, node.end.col, node.end.sheet, ctx, true)
      : node.type === "referenceRange" ? evaluateReferenceRange(node, ctx, true)
      : node.type === "union" ? evaluateUnion(node, ctx, true)
      : node.type === "structuredReference" ? ctx.resolveStructuredReference?.(node, true) ?? new SpreadsheetError(ErrorType.REF)
      : evaluateSpillReference(node as Extract<ASTNode, {type: "postfixOp"}>, ctx, true));
  }
  if (node.type === "call") {
    ctx.resources?.step?.();
    return formulaResult(evaluateLambdaCall(node, ctx, true));
  }
  if (node.type === "functionCall") {
    const definition = ctx.functionRegistry?.getFunctionDefinition(node.functionId)
      ?? ctx.functionRegistry?.resolveFunctionDefinition(node.sourceName);
    if (definition?.referenceCall) {
      ctx.resources?.step?.();
      return definition.referenceCall.execute(node.args, ctx, evaluateResult, evaluateReferenceResult);
    }
  }
  return evaluateResult(node, ctx);
}

export function evaluate(node: ASTNode, ctx: EvalContext): FormulaResult {
  return formulaValue(evaluateInternal(node, ctx));
}

/** One evaluator; ordinary callers project values, cell results retain presentation. */
export function evaluateResult(node: ASTNode, ctx: EvalContext): FormulaEvaluationResult {
  return formulaResult(evaluateInternal(node, ctx));
}

/** Cell and defined-name roots opt in without changing recursive callbacks. */
export function evaluateFormulaRootResult(node: ASTNode, ctx: EvalContext, cancelAtRoot: boolean): FormulaEvaluationResult {
  return formulaResult(evaluateInternal(node, ctx, cancelAtRoot));
}

function evaluateLambdaCall(node: Extract<ASTNode, {type: "call"}>, ctx: EvalContext, reference: boolean): FormulaResult | FormulaEvaluationResult {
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
    const value = formulaValue(evaluateReferenceResult(arg, ctx));
    if (isError(value)) return value;
    args.push(value);
  }
  const invocationContext = resolved ? Object.create(resolved.context ?? ctx) as EvalContext : ctx;
  if (resolved?.currentSheet) invocationContext.currentSheet = resolved.currentSheet;
  if (resolved?.currentCell) invocationContext.currentCell = resolved.currentCell;
  return invokeLambda(lambda, args, invocationContext, reference ? evaluateReferenceResult : evaluateResult);
}

function evaluateInternal(node: ASTNode, ctx: EvalContext, snap = false): FormulaResult | FormulaEvaluationResult {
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
        const presented = node.qualifier ? undefined : ctx.resultNames?.[normalized];
        if (presented !== undefined) return presented;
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
      {
        return createContiguousRange(node.start.row, node.start.col, node.start.sheet,
          node.end.row, node.end.col, node.end.sheet, ctx);
      }

      case "referenceRange": return evaluateReferenceRange(node, ctx, false);

      case "unaryOp": {
        if (node.op === "@") return intersectResult(evaluateReferenceResult(node.operand, ctx), ctx);
        return evaluateUnaryResult(node.op, evaluateOperand(node.operand, ctx), ctx);
      }

      case "postfixOp": {
        if (node.op === "#") return evaluateSpillReference(node, ctx, false);
        return evaluatePostfixResult(evaluateOperand(node.operand, ctx), ctx);
      }

      case "binaryOp": {
        if (node.op !== "&") return evaluateBinaryOp(node.op, node.left, node.right, ctx, snap);
        const left = evaluateResult(node.left, ctx);
        const leftValue = scalarizeOperatorReference(left.value);
        if (isError(leftValue)) return leftValue;
        const right = evaluateResult(node.right, ctx);
        if (isError(right.value)) return right.value;
        const value = evaluateBinaryResult(node.op, leftValue, right.value, ctx);
        if (!left.hyperlinkTargets && !right.hyperlinkTargets) return value;
        const height = isArrayLikeValue(value) ? value.height : 1, width = isArrayLikeValue(value) ? value.width : 1;
        const at = (result: FormulaEvaluationResult, row:number,col:number) => {
          const source=result.value, r=isArrayLikeValue(source)&&source.height>1?row:0,c=isArrayLikeValue(source)&&source.width>1?col:0;
          return result.hyperlinkTargets?.[r]?.[c] ?? (isArrayLikeValue(source)?source.values[r]?.[c]??null:source);
        };
        // Excel applies concatenation to destinations too, using the same operands.
        const hyperlinkTargets=Array.from({length:height},(_,row)=>Array.from({length:width},(_,col)=>{
          const linked=(r:FormulaEvaluationResult)=>r.hyperlinkTargets?.[isArrayLikeValue(r.value)&&r.value.height>1?row:0]?.[isArrayLikeValue(r.value)&&r.value.width>1?col:0]!=null;
          return linked(left)||linked(right) ? coerceScalarToText(at(left,row,col),ctx)+coerceScalarToText(at(right,row,col),ctx):null;
        }));
        return {kind:"evaluation",value,hyperlinkTargets};
      }

      case "functionCall": {
        const registry = ctx.functionRegistry;
        const definition = registry?.getFunctionDefinition(node.functionId)
          ?? registry?.resolveFunctionDefinition(node.sourceName);
        if (!definition) {
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        }
        return definition.resultCall ? definition.resultCall.execute(node.args, ctx, evaluateResult, evaluateReferenceResult)
          : executeFormulaFunction(definition, node.args, ctx, evaluate);
      }

      case "call": return evaluateLambdaCall(node, ctx, false);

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

      case "union": return evaluateUnion(node, ctx, false);
    }
  } catch {
    return new SpreadsheetError(ErrorType.VALUE);
  }
}

function evaluateReferenceRange(node: Extract<ASTNode, {type: "referenceRange"}>, ctx: EvalContext, deferred: boolean): FormulaResult {
  const start = resolveReferenceEndpoint(node.start, ctx);
  if (isError(start)) return start;
  const end = resolveReferenceEndpoint(node.end, ctx);
  if (isError(end)) return end;
  if (start.sheet !== end.sheet) return new SpreadsheetError(ErrorType.VALUE);

  const endRow = Math.max(start.startRow + start.height - 1, end.startRow + end.height - 1);
  const endCol = Math.max(start.startCol + start.width - 1, end.startCol + end.width - 1);
  const startRow = Math.min(start.startRow, end.startRow);
  const lastRow = Math.max(start.startRow, endRow);
  const startCol = Math.min(start.startCol, end.startCol);
  const lastCol = Math.max(start.startCol, endCol);
  return referenceFromBounds({
    sheet: start.sheet,
    startRow,
    startCol,
    height: (lastRow - startRow) + 1,
    width: (lastCol - startCol) + 1,
  }, ctx, deferred);
}

function evaluateSpillReference(node: Extract<ASTNode, {type: "postfixOp"}>, ctx: EvalContext, deferred: boolean): FormulaResult {
  const reference = formulaValue(evaluateReferenceResult(node.operand, ctx));
  if (isError(reference)) return reference;
  if (isMultiAreaReferenceValue(reference)) return new SpreadsheetError(ErrorType.REF);
  if (!isReferenceValue(reference)) return new SpreadsheetError(ErrorType.VALUE);
  if (reference.height !== 1 || reference.width !== 1) return new SpreadsheetError(ErrorType.REF);
  return ctx.resolveSpillReference?.(reference.sheet, reference.startRow, reference.startCol, deferred)
    ?? new SpreadsheetError(ErrorType.REF);
}

function evaluateUnion(node: Extract<ASTNode, {type: "union"}>, ctx: EvalContext, deferred: boolean): FormulaResult {
  const areas: FormulaReferenceValue[] = [];
  for (const area of node.areas) {
    const result = deferred ? formulaValue(evaluateReferenceResult(area, ctx))
      : area.type === "cellRef" ? createReferenceFromCellRef(area.ref, ctx) : evaluate(area, ctx);
    if (isError(result)) return result;
    if (isReferenceValue(result)) areas.push(result);
    else if (isMultiAreaReferenceValue(result)) areas.push(...result.areas);
    else return new SpreadsheetError(ErrorType.VALUE);
  }
  return deferred ? createDeferredMultiAreaReferenceValue(areas) : createMultiAreaReferenceValue(areas);
}

/** Excel's @ keeps reference identity; value arrays instead select top-left.
 * Selection retains deferred geometry; value consumers use bounded host reads. */
function intersectResult(result: FormulaEvaluationResult, ctx: EvalContext): FormulaEvaluationResult {
  const source = result.value;
  if (isMultiAreaReferenceValue(source)) return formulaResult(new SpreadsheetError(ErrorType.VALUE));
  if (!isArrayLikeValue(source)) return result;
  const row = isReferenceValue(source) && source.height > 1 ? (ctx.currentCell?.row ?? -1) - source.startRow : 0;
  const col = isReferenceValue(source) && source.width > 1 ? (ctx.currentCell?.col ?? -1) - source.startCol : 0;
  if (row < 0 || row >= source.height || col < 0 || col >= source.width) return formulaResult(new SpreadsheetError(ErrorType.VALUE));
  const value = isReferenceValue(source) ? selectReferenceCell(source, row, col) : source.values[row]?.[col] ?? null;
  return {
    kind: "evaluation",
    value,
    ...(result.hyperlinkTargets ? {hyperlinkTargets: [[result.hyperlinkTargets[row]?.[col] ?? null]]} : {}),
  };
}

function evaluateBinaryOp(
  op: string,
  leftNode: ASTNode,
  rightNode: ASTNode,
  ctx: EvalContext,
  snap = false,
): FormulaResult {
  const left = scalarizeOperatorReference(evaluateOperand(leftNode, ctx));
  if (isError(left)) return left;
  const right = evaluateOperand(rightNode, ctx);
  if (isError(right)) return right;

  return evaluateBinaryResult(op, left, right, ctx, snap);
}

/** Operators consume singleton references like direct cells. Value arrays and
 * reference consumers retain their existing shape and identity contracts.
 * Resolve the left operand before evaluating the right to preserve error precedence. */
function scalarizeOperatorReference(value: FormulaResult): FormulaResult {
  return isReferenceValue(value) && value.height === 1 && value.width === 1
    ? value.values[0]?.[0] ?? null : value;
}

function evaluateUnaryResult(op: string, operand: FormulaResult, ctx: EvalContext): FormulaResult {
  operand = scalarizeOperatorReference(operand);
  if (op === "+") return liftUnary(operand, value => value, {resources: ctx.resources, uniformTails: true});
  return liftUnary(operand, value => {
    const num = coerceScalarToNumeric(value, ctx);
    if (isError(num)) return num;
    return op === "-" ? ctx.numeric.mul(ctx.numeric.fromNumber(-1), num) : num;
  }, {resources: ctx.resources, uniformTails: true});
}

function evaluatePostfixResult(operand: FormulaResult, ctx: EvalContext): FormulaResult {
  operand = scalarizeOperatorReference(operand);
  return liftUnary(operand, value => {
    const num = coerceScalarToNumeric(value, ctx);
    return isError(num) ? num : ctx.numeric.div(num, ctx.numeric.fromNumber(100));
  }, {resources: ctx.resources, uniformTails: true});
}

function evaluateBinaryResult(op: string, left: FormulaResult, right: FormulaResult, ctx: EvalContext, snap = false): FormulaResult {
  left = scalarizeOperatorReference(left);
  right = scalarizeOperatorReference(right);
  if (isError(left)) return left;
  if (isError(right)) return right;

  if (op === ">" || op === "<" || op === ">=" || op === "<=" || op === "=" || op === "<>") {
    return compareValues(op, left, right, ctx);
  }

  if (op === "&" || op === "+" || op === "-" || op === "*" || op === "/" || op === "^") {
    return evaluateLiftedBinaryOp(op, left, right, ctx, snap);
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
  | {readonly type: "omitted"}
  | {readonly type: "cellRef"; readonly row: number; readonly col: number; readonly sheet: string | undefined}
  | {readonly type: "range"; readonly start: ScalarCoordinate; readonly end: ScalarCoordinate}
  | {readonly type: "unaryOp"; readonly op: "+" | "-"; readonly operand: ScalarInstruction}
  | {readonly type: "postfixOp"; readonly operand: ScalarInstruction}
  | {readonly type: "binaryOp"; readonly cancelAtRoot?: boolean; readonly op: string; readonly left: ScalarInstruction; readonly right: ScalarInstruction}
  | {readonly type: "functionCall"; readonly functionId: string; readonly sourceName: string; readonly args: readonly ScalarInstruction[]};

export interface ScalarCoordinate {readonly row: number; readonly col: number; readonly sheet: string | undefined}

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

/** Operator operands read a direct range like the interpreter's evaluateOperand;
 * readOperatorRange makes the node charge and holds the exception boundary itself. */
function compileOperand(node: ScalarInstruction): ScalarExecutable {
  if (node.type !== "range") return compileScalarInstructions(node);
  return (parameters, ctx) => readOperatorRange(deferred => createContiguousRange(
    parameters.numbers[parameters.numberStart + node.start.row], parameters.numbers[parameters.numberStart + node.start.col], node.start.sheet,
    parameters.numbers[parameters.numberStart + node.end.row], parameters.numbers[parameters.numberStart + node.end.col], node.end.sheet, ctx, deferred), ctx);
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
    case "omitted": return chargedScalarNode(() => new SpreadsheetError(ErrorType.VALUE));
    case "cellRef": return chargedScalarNode((parameters, ctx) => {
      const row = parameters.numbers[parameters.numberStart + node.row], col = parameters.numbers[parameters.numberStart + node.col];
      return isCellCoordinate(row, col) ? ctx.getCellValue(node.sheet ?? ctx.currentSheet, row, col) : new SpreadsheetError(ErrorType.REF);
    });
    case "range": return chargedScalarNode((parameters, ctx) => createContiguousRange(
      parameters.numbers[parameters.numberStart + node.start.row], parameters.numbers[parameters.numberStart + node.start.col], node.start.sheet,
      parameters.numbers[parameters.numberStart + node.end.row], parameters.numbers[parameters.numberStart + node.end.col], node.end.sheet, ctx));
    case "unaryOp": {
      const child = compileOperand(node.operand);
      return chargedScalarNode((parameters, ctx) => evaluateUnaryResult(node.op, child(parameters, ctx), ctx));
    }
    case "postfixOp": {
      const child = compileOperand(node.operand);
      return chargedScalarNode((parameters, ctx) => evaluatePostfixResult(child(parameters, ctx), ctx));
    }
    case "binaryOp": {
      const operand = node.op === "&" ? compileScalarInstructions : compileOperand;
      const left = operand(node.left), right = operand(node.right);
      return chargedScalarNode((parameters, ctx) => {
        const l = scalarizeOperatorReference(left(parameters, ctx));
        if (isError(l)) return l;
        const r = right(parameters, ctx);
        return isError(r) ? r : evaluateBinaryResult(node.op, l, r, ctx, node.cancelAtRoot);
      });
    }
    case "functionCall": {
      const args = node.args.map(compileScalarInstructions);
      return chargedScalarNode((parameters, ctx) => {
        const registry = ctx.functionRegistry;
        const definition = registry?.getFunctionDefinition(node.functionId)
          ?? registry?.resolveFunctionDefinition(node.sourceName);
        if (!definition?.compiledCall) return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        return definition.compiledCall.execute(args.map((arg, index) => ({omitted: node.args[index].type === "omitted",
          evaluate: () => arg(parameters, ctx)})), ctx);
      });
    }
  }
}

/** Same operation semantics, node charges, exception boundaries and left-first
 * reads as evaluate(). Scalar describes syntax, not the values references return.
 * Test oracle for the compiled path only: ranges stay eager here. */
export function evaluateScalarInstructions(node: ScalarInstruction, parameters: ScalarParameters, ctx: EvalContext): FormulaResult {
  try {
    ctx.resources?.step?.();
    switch (node.type) {
      case "number": return ctx.numeric.parseFormulaLiteral(parameters.texts[parameters.textStart + node.literal])
        ?? new SpreadsheetError(ErrorType.VALUE);
      case "string": return parameters.texts[parameters.textStart + node.value];
      case "boolean": return node.value;
      case "error": return new SpreadsheetError(node.errorType);
      case "omitted": return new SpreadsheetError(ErrorType.VALUE);
      case "cellRef": {
        const row = parameters.numbers[parameters.numberStart + node.row], col = parameters.numbers[parameters.numberStart + node.col];
        return isCellCoordinate(row, col) ? ctx.getCellValue(node.sheet ?? ctx.currentSheet, row, col) : new SpreadsheetError(ErrorType.REF);
      }
      case "range": return createContiguousRange(
        parameters.numbers[parameters.numberStart + node.start.row], parameters.numbers[parameters.numberStart + node.start.col], node.start.sheet,
        parameters.numbers[parameters.numberStart + node.end.row], parameters.numbers[parameters.numberStart + node.end.col], node.end.sheet, ctx);
      case "unaryOp": return evaluateUnaryResult(node.op, evaluateScalarInstructions(node.operand, parameters, ctx), ctx);
      case "postfixOp": return evaluatePostfixResult(evaluateScalarInstructions(node.operand, parameters, ctx), ctx);
      case "binaryOp": {
        const left = scalarizeOperatorReference(evaluateScalarInstructions(node.left, parameters, ctx));
        if (isError(left)) return left;
        const right = evaluateScalarInstructions(node.right, parameters, ctx);
        if (isError(right)) return right;
        return evaluateBinaryResult(node.op, left, right, ctx, node.cancelAtRoot);
      }
      case "functionCall": {
        const registry = ctx.functionRegistry;
        const definition = registry?.getFunctionDefinition(node.functionId)
          ?? registry?.resolveFunctionDefinition(node.sourceName);
        if (!definition?.compiledCall) return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        return definition.compiledCall.execute(node.args.map(arg => ({omitted: arg.type === "omitted",
          evaluate: () => evaluateScalarInstructions(arg, parameters, ctx)})), ctx);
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
    { resources: ctx.resources, uniformTails: true },
  );
}

/** Excel comparisons preserve scalar types. Only blank adopts the other type. */
export function compareScalarValues(
  op: string,
  left: CellValue,
  right: CellValue,
  ctx: EvalContext,
): boolean | SpreadsheetError {
  if (isError(left)) return left;
  if (isError(right)) return right;
  const comparable = (value: CellValue): string | number | boolean | null =>
    isNumericValue(value) ? ctx.numeric.toApproxNumber(value) : value as string | number | boolean | null;
  let l = comparable(left), r = comparable(right);
  const blankAs = (other: typeof l) => typeof other === "string" ? "" : typeof other === "boolean" ? false : 0;
  if (l === null) l = blankAs(r);
  if (r === null) r = blankAs(l);
  const rank = (value: typeof l) => typeof value === "number" ? 0 : typeof value === "string" ? 1 : 2;
  let comparison: number;
  if (typeof l !== typeof r) comparison = rank(l) - rank(r);
  else {
    if (typeof l === "string") l = l.toLowerCase();
    if (typeof r === "string") r = r.toLowerCase();
    comparison = l === r ? 0 : l < r ? -1 : 1;
  }
  switch (op) {
    case ">": return comparison > 0;
    case "<": return comparison < 0;
    case ">=": return comparison >= 0;
    case "<=": return comparison <= 0;
    case "=": return comparison === 0;
    case "<>": return comparison !== 0;
    default: return false;
  }
}

function evaluateLiftedBinaryOp(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
  snap = false,
): FormulaResult {
  if (!isArrayLikeValue(left) && !isArrayLikeValue(right)) return evaluateScalarBinaryOp(op, left, right, ctx, snap);
  return liftBinary(
    left,
    right,
    (leftValue, rightValue) => evaluateScalarBinaryOp(op, leftValue, rightValue, ctx, snap),
    { resources: ctx.resources, uniformTails: true },
  );
}

function evaluateScalarBinaryOp(
  op: string,
  left: CellValue,
  right: CellValue,
  ctx: EvalContext,
  snap = false,
): CellValue {
  if (op === "&") {
    return coerceScalarToText(left, ctx) + coerceScalarToText(right, ctx);
  }

  const l = coerceScalarToNumeric(left, ctx);
  if (isError(l)) return l;
  const r = coerceScalarToNumeric(right, ctx);
  if (isError(r)) return r;

  switch (op) {
    case "+": case "-": {
      const result = op === "+" ? ctx.numeric.add(l, r) : ctx.numeric.sub(l, r);
      if (!snap || isError(result)) return result;
      return snapNearZeroSum(l.value, r.value, result.value) === 0
        ? ctx.numeric.fromNumber(0) : result;
    }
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
