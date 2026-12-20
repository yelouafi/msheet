import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import { readConditionalFormatCell, runConditionalFormatRead } from "./cell-reader";
import { normalizeBounds } from "@msheet/core/bounds";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import {
  numericToApproxNumber,
} from "@msheet/core/numeric";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  resolveNamedRange,
  resolveQualifiedNamedRange,
} from "@msheet/core/named-ranges";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";
import type {
  CellCoord,
  CellData,
  CellRef,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import type { ASTNode } from "@msheet/formula/ast";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  isRuleFormulaResultTruthy,
} from "@msheet/formula/coercion";
import { evaluate, evaluateReferenceResult, evaluateFormulaRootResult } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import { resolveNamedRangeFormulaResult } from "@msheet/formula/grid-runtime";
import { parse } from "@msheet/formula/parser";
import {
  getArrayLikeTopLeftValue,
  createReferenceValue, createDeferredReferenceValue, markBlankTail, type FormulaReferenceBounds,
  isArrayLikeValue,
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { tokenize } from "@msheet/formula/tokenizer";
import { getFormulaExpression } from "./formula-input";
import type { ConditionalFormatEvaluationOptions } from "./types";

const conditionalFormulaAstCache = new Map<string, ASTNode | null>();
const conditionalFormulaAstCachesByRegistry = new WeakMap<
  FormulaFunctionRegistryReadView,
  Map<string, ASTNode | null>
>();
const CONDITIONAL_FORMULA_AST_CACHE_LIMIT = 1_000;

function getConditionalFormulaAstCache(
  functionRegistry?: FormulaFunctionRegistryReadView,
): Map<string, ASTNode | null> {
  if (!functionRegistry) return conditionalFormulaAstCache;

  const existingCache = conditionalFormulaAstCachesByRegistry.get(functionRegistry);
  if (existingCache) return existingCache;

  const createdCache = new Map<string, ASTNode | null>();
  conditionalFormulaAstCachesByRegistry.set(functionRegistry, createdCache);
  return createdCache;
}

function shiftFormulaRef(ref: CellRef, rowOffset: number, colOffset: number): CellRef {
  return {
    ...ref,
    row: ref.absRow ? ref.row : ref.row + rowOffset,
    col: ref.absCol ? ref.col : ref.col + colOffset,
  };
}

function shiftFormulaAst(node: ASTNode, rowOffset: number, colOffset: number): ASTNode {
  switch (node.type) {
    case "cellRef":
      return {
        ...node,
        ref: shiftFormulaRef(node.ref, rowOffset, colOffset),
      };
    case "range":
      return {
        ...node,
        start: shiftFormulaRef(node.start, rowOffset, colOffset),
        end: shiftFormulaRef(node.end, rowOffset, colOffset),
      };
    case "referenceRange":
      return {
        ...node,
        start: shiftFormulaAst(node.start, rowOffset, colOffset),
        end: shiftFormulaAst(node.end, rowOffset, colOffset),
      };
    case "binaryOp":
      return {
        ...node,
        left: shiftFormulaAst(node.left, rowOffset, colOffset),
        right: shiftFormulaAst(node.right, rowOffset, colOffset),
      };
    case "unaryOp":
    case "postfixOp":
      return {
        ...node,
        operand: shiftFormulaAst(node.operand, rowOffset, colOffset),
      };
    case "functionCall":
      return {
        ...node,
        args: node.args.map((arg) => shiftFormulaAst(arg, rowOffset, colOffset)),
      };
    case "call":
      return {
        ...node,
        callee: shiftFormulaAst(node.callee, rowOffset, colOffset),
        args: node.args.map((arg) => shiftFormulaAst(arg, rowOffset, colOffset)),
      };
    case "arrayConstant":
      return {
        ...node,
        rows: node.rows.map((row) =>
          row.map((element) => shiftFormulaAst(element, rowOffset, colOffset))),
      };
    case "union":
      return {
        ...node,
        areas: node.areas.map((area) => shiftFormulaAst(area, rowOffset, colOffset)),
      };
    case "number":
    case "string":
    case "boolean":
    case "error":
    case "omitted":
    case "name":
    case "structuredReference":
      return node;
  }
}

export function getFormulaRuleAnchor(rule: ConditionalFormatRule): CellCoord {
  if (rule.formulaAnchor) return { ...rule.formulaAnchor };
  const firstRange = rule.ranges[0];
  if (!firstRange) return { row: 0, col: 0 };
  return normalizeBounds(firstRange).topLeft;
}

function buildFormulaSheetMaps(
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): {
  sheets: Record<string, Worksheet>;
  sheetIdToName: Record<string, string>;
  sheetNameToId: Record<string, string>;
} {
  // Formula evaluation reads Workbook graphs without mutating them. Keep the
  // legacy EvalContext compatibility cast isolated at this package boundary.
  const sheets = (options.sheets ?? { [sheet.id]: sheet }) as Record<string, Worksheet>;
  const sheetOrder = options.sheetOrder ?? Object.keys(sheets);
  const sheetIdToName: Record<string, string> = Object.create(null);
  const sheetNameToId: Record<string, string> = Object.create(null);

  for (const sheetId of sheetOrder) {
    const targetSheet = sheets[sheetId];
    if (!targetSheet) continue;
    sheetIdToName[sheetId] = targetSheet.name;
    sheetNameToId[targetSheet.name.toUpperCase()] = sheetId;
  }

  return { sheets, sheetIdToName, sheetNameToId };
}

function buildConditionalFormulaEvalContext(
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): EvalContext {
  const { sheets, sheetIdToName, sheetNameToId } = buildFormulaSheetMaps(sheet, options);
  const namedRanges = (options.namedRanges ?? {}) as Record<string, NamedRange>;
  const numeric = options.conversion.numeric;
  const currentSheetName = sheetIdToName[sheet.id] ?? sheet.name;
  const clock = options.clock;
  const resolvingDefinedNames = new Set<string>();
  // Formula text addresses display names. Internal IDs are deliberately not
  // aliases: a legitimate display name may equal another sheet's ID.
  const findSheet = (name: string): Worksheet | undefined => {
    const id = sheetNameToId[name.toUpperCase()];
    return id === undefined ? undefined : sheets[id];
  };

  function referenceFromBounds(bounds: FormulaReferenceBounds, deferred = false) {
    const read = (target: FormulaReferenceBounds) => ctx.getRangeValues(target.sheet, target.startRow, target.startCol,
      target.startRow + target.height - 1, target.startCol + target.width - 1);
    return deferred ? createDeferredReferenceValue(bounds, read) : createReferenceValue({...bounds, values: read(bounds)});
  }

  const ctx: EvalContext = {
    currentSheet: currentSheetName,
    currentCell: coord,
    numeric,
    conversion: options.conversion,
    clock,
    functionRegistry: options.functionRegistry,
    resources: options.resources && {
      step: () => runConditionalFormatRead(options, () => options.resources?.step?.()),
      reserveArray: (height, width) => runConditionalFormatRead(options, () => options.resources?.reserveArray?.(height, width)),
    },
    resolveStructuredReference(reference, referenceIntent = false) {
      if (!options.resolveTableReference) return undefined;
      const resolved = runConditionalFormatRead(options, () => options.resolveTableReference!(reference,
        {sheetId: sheetNameToId[ctx.currentSheet.toUpperCase()] ?? sheet.id, cell: ctx.currentCell ?? coord}));
      if (!resolved || resolved instanceof SpreadsheetError) return resolved;
      const target = sheets[resolved.sheetId];
      if (!target) return new SpreadsheetError(ErrorType.REF);
      const {topLeft, bottomRight} = normalizeBounds(resolved.range);
      return referenceFromBounds({sheet: target.name, startRow: topLeft.row, startCol: topLeft.col,
        height: bottomRight.row - topLeft.row + 1, width: bottomRight.col - topLeft.col + 1}, referenceIntent);
    },
    resolveDefinedName(name: string, qualifier?: string, referenceIntent = false) {
      const currentSheetId = sheetNameToId[ctx.currentSheet.toUpperCase()] ?? sheet.id;
      const namedRange = qualifier
        ? resolveQualifiedNamedRange(
            namedRanges,
            name,
            qualifier,
            sheets,
            options.workbookName,
          )
        : resolveNamedRange(namedRanges, name, currentSheetId);
      if (namedRange?.refersTo) {
        const storageKey = getNamedRangeStorageKey(
          namedRange.name,
          getNamedRangeScope(namedRange),
        );
        if (resolvingDefinedNames.has(storageKey)) {
          return new SpreadsheetError(ErrorType.CYCLE);
        }
        const baseCell = namedRange.baseCell ?? namedRange.start;
        const callerCell = ctx.currentCell ?? baseCell;
        const resolved = options.resolveNameFormula ? runConditionalFormatRead(options,
          () => options.resolveNameFormula!(namedRange, {sheetId: currentSheetId, cell: callerCell})) : undefined;
        const expression = getFormulaExpression(resolved ?? namedRange.refersTo);
        if (expression === null) return new SpreadsheetError(ErrorType.NAME);
        try {
          const definedNameAst = shiftFormulaAst(
            parse(tokenize(expression), {
              functionRegistry: options.functionRegistry,
            }),
            resolved === undefined ? callerCell.row - baseCell.row : 0,
            resolved === undefined ? callerCell.col - baseCell.col : 0,
          );
          const scope = getNamedRangeScope(namedRange);
          const evaluationSheetId = scope.kind === "worksheet"
            ? scope.sheetId
            : currentSheetId;
          const previousSheet = ctx.currentSheet;
          ctx.currentSheet = sheetIdToName[evaluationSheetId] ?? evaluationSheetId;
          resolvingDefinedNames.add(storageKey);
          try {
            return cancelsAtFormulaRoot(definedNameAst) ? evaluateFormulaRootResult(definedNameAst, ctx, true).value
              : referenceIntent ? evaluateReferenceResult(definedNameAst, ctx).value : evaluate(definedNameAst, ctx);
          } finally {
            resolvingDefinedNames.delete(storageKey);
            ctx.currentSheet = previousSheet;
          }
        } catch {
          return new SpreadsheetError(ErrorType.NAME);
        }
      }
      return resolveNamedRangeFormulaResult(
        namedRange,
        sheets,
        (sheetName, startRow, startCol, endRow, endCol) =>
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol),
        referenceIntent,
      );
    },
    resolveSpillReference(sheetName, row, col, referenceIntent = false) {
      const target = findSheet(sheetName);
      if (!target) return new SpreadsheetError(ErrorType.REF);
      const cell = readConditionalFormatCell(target, row, col, options);
      if (!cell || (cell.source && cell.source.kind !== "formula") || cell.spill?.kind === "child" || getFormulaExpression(cell.input) === null)
        return new SpreadsheetError(ErrorType.REF);
      const spill = cell.spill?.kind === "anchor" ? cell.spill : {height: 1, width: 1};
      return referenceFromBounds({sheet: target.name, startRow: row, startCol: col, height: spill.height, width: spill.width}, referenceIntent);
    },
    getCellValue(sheetName: string, row: number, col: number) {
      const targetSheet = findSheet(sheetName);
      if (!targetSheet || row < 0 || col < 0) return new SpreadsheetError(ErrorType.REF);
      const cell = readConditionalFormatCell(targetSheet, row, col, options);
      return cell?.value ?? null;
    },
    getCellInput(sheetName: string, row: number, col: number) {
      const targetSheet = findSheet(sheetName);
      if (!targetSheet || row < 0 || col < 0) return null;
      const cell = readConditionalFormatCell(targetSheet, row, col, options);
      return cell?.input ?? null;
    },
    isSheetFilterMode(sheetName: string) {
      const targetSheet = findSheet(sheetName);
      return targetSheet ? runConditionalFormatRead(options, () => options.isSheetFilterMode?.(targetSheet.id) ?? false) : false;
    },
    isRowFiltered(sheetName: string, row: number) {
      return !!findSheet(sheetName)?.filteredRows?.[row];
    },
    isRowManuallyHidden(sheetName: string, row: number) {
      const targetSheet = findSheet(sheetName);
      return !!targetSheet?.hiddenRows?.[row]
        || isWorksheetOutlineIndexHidden(targetSheet?.rowGroups, row);
    },
    getRangeExtent: options.rangeExtent ? (sheetName: string, startRow: number, startCol: number, endRow: number, endCol: number) => {
      const targetSheet = findSheet(sheetName);
      return targetSheet ? runConditionalFormatRead(options, () => options.rangeExtent!(targetSheet.id, startRow, startCol, endRow, endCol)) : endRow;
    } : undefined,
    getRangeValues(sheetName: string, startRow: number, startCol: number, endRow: number, endCol: number) {
      const targetSheet = findSheet(sheetName);
      if (!targetSheet || startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0) return [];
      const height = endRow - startRow + 1, width = endCol - startCol + 1;
      if (height < 1 || width < 1) return [];
      const last = ctx.getRangeExtent?.(sheetName, startRow, startCol, endRow, endCol) ?? endRow;
      if (options.reserveFormulaRange && last >= startRow) runConditionalFormatRead(options, () => options.reserveFormulaRange!(last - startRow + 1, width));
      const result: CellData["value"][][] = [];
      for (let row = startRow; row <= last; row++) {
        const values: CellData["value"][] = [];
        for (let col = startCol; col <= endCol; col++) {
          const cell = readConditionalFormatCell(targetSheet, row, col, options);
          values.push(cell?.value ?? null);
        }
        result.push(values);
      }
      if (last < endRow) {
        // One shared blank row stands for every row past the extent.
        const start = result.length;
        result.length = height;
        result.fill(Object.freeze(Array.from({ length: width }, () => null)) as CellData["value"][], start);
        markBlankTail(result, start);
      }
      return result;
    },
  };

  return ctx;
}

function evaluateConditionalFormula(
  formula: string,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
  evaluation: "cell" | "ruleThreshold" = "cell",
): FormulaResult | null {
  const resolved = options.resolveFormula ? runConditionalFormatRead(options, () => options.resolveFormula!(Object.freeze({
    sheetId: sheet.id, ruleId: rule.id, cell: Object.freeze({...coord}), formula, evaluation,
  }))) : undefined;
  const resolvedEvaluation = runConditionalFormatRead(options, () => {
    if (resolved === undefined || typeof resolved === "string") return {formula: resolved ?? formula, cell: {...coord}};
    const {row, col} = resolved.cell;
    if (typeof resolved.formula !== "string" || ![row, col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid resolved conditional-format formula.");
    if (evaluation === "cell" && (row !== coord.row || col !== coord.col))
      throw new TypeError("Resolved conditional-format formula changed its cell caller.");
    return {formula: resolved.formula, cell: {row, col}};
  });
  const evaluationCoord = resolvedEvaluation.cell;
  const expression = getFormulaExpression(resolvedEvaluation.formula);
  if (!expression) return null;
  const astCache = getConditionalFormulaAstCache(options.functionRegistry);

  if (!astCache.has(expression)) {
    if (astCache.size > CONDITIONAL_FORMULA_AST_CACHE_LIMIT) {
      astCache.clear();
    }
    try {
      astCache.set(expression, parse(tokenize(expression), {
        functionRegistry: options.functionRegistry,
      }));
    } catch {
      astCache.set(expression, null);
    }
  }

  const ast = astCache.get(expression);
  if (!ast) {
    return null;
  }

  const anchor = resolved === undefined ? getFormulaRuleAnchor(rule) : evaluationCoord;
  const shiftedAst = shiftFormulaAst(ast, evaluationCoord.row - anchor.row, evaluationCoord.col - anchor.col);
  const ctx = buildConditionalFormulaEvalContext(sheet, evaluationCoord, options);
  if (options.createRandomSource) {
    const random = runConditionalFormatRead(options, () => options.createRandomSource!({
      sheetId: sheet.id, cell: {...evaluationCoord}, ruleId: rule.id, expression,
    }));
    ctx.random = () => runConditionalFormatRead(options, random);
  }
  return evaluate(shiftedAst, ctx);
}

export function evaluateFormulaCondition(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const result = evaluateConditionalFormula(
    rule.condition.type === "formula" ? rule.condition.formula : "",
    rule,
    sheet,
    coord,
    options,
  );
  if (result === null || isError(result)) return false;
  return isRuleFormulaResultTruthy(result, options.conversion.numeric);
}

function evaluateFormulaOperandScalar(
  operand: ConditionalFormatFormulaOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
  evaluation: "cell" | "ruleThreshold" = "cell",
): CellData["value"] | undefined {
  const result = evaluateConditionalFormula(operand.formula, rule, sheet, coord, options, evaluation);
  if (result === null) return undefined;
  const scalar = isArrayLikeValue(result)
    ? getArrayLikeTopLeftValue(result)
    : materializeFormulaResult(result);
  return isError(scalar) ? undefined : scalar;
}

export function evaluateNumberOperand(
  operand: ConditionalFormatNumberOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
  evaluation: "cell" | "ruleThreshold" = "cell",
): number | null {
  if (typeof operand === "number") return Number.isFinite(operand) ? operand : null;
  const scalar = evaluateFormulaOperandScalar(operand, rule, sheet, coord, options, evaluation);
  if (scalar === undefined) return null;
  const numeric = coerceScalarToNumeric(scalar, options);
  return isError(numeric) ? null : numericToApproxNumber(numeric);
}

export function evaluateTextOperand(
  operand: ConditionalFormatTextOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): string | null {
  if (typeof operand === "string") return operand;
  const scalar = evaluateFormulaOperandScalar(operand, rule, sheet, coord, options);
  if (scalar === undefined) return null;
  return coerceScalarToText(scalar, options);
}
