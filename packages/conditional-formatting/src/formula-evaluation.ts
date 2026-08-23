import { cellKey } from "@msheet/core/cell-address";
import { normalizeBounds } from "@msheet/core/bounds";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import {
  numberBackend,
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
  isTruthyValue,
} from "@msheet/formula/coercion";
import { evaluate } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import { resolveNamedRangeFormulaResult } from "@msheet/formula/grid-runtime";
import { parse } from "@msheet/formula/parser";
import {
  getArrayLikeTopLeftValue,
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
        start: shiftFormulaRef(node.start, rowOffset, colOffset),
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
  const sheetOrder = options.sheetOrder ?? [sheet.id];
  const sheetIdToName: Record<string, string> = {};
  const sheetNameToId: Record<string, string> = {};

  for (const sheetId of sheetOrder) {
    const targetSheet = sheets[sheetId];
    if (!targetSheet) continue;
    sheetIdToName[sheetId] = targetSheet.name;
    sheetNameToId[targetSheet.name] = sheetId;
    sheetNameToId[sheetId] = sheetId;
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
  const numeric = options.numeric ?? numberBackend;
  const currentSheetName = sheetIdToName[sheet.id] ?? sheet.name;
  const evaluationNow = options.now ?? new Date();
  const resolvingDefinedNames = new Set<string>();

  const ctx: EvalContext = {
    currentSheet: currentSheetName,
    currentCell: coord,
    numeric,
    locale: options.locale,
    dateOrderPreference: options.dateOrderPreference ?? "browser",
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    now: evaluationNow,
    functionRegistry: options.functionRegistry,
    resolveDefinedName(name: string, qualifier?: string) {
      const currentSheetId = sheetNameToId[ctx.currentSheet] ?? sheet.id;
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
        const expression = getFormulaExpression(namedRange.refersTo);
        if (expression === null) return new SpreadsheetError(ErrorType.NAME);
        try {
          const definedNameAst = shiftFormulaAst(
            parse(tokenize(expression), {
              functionRegistry: options.functionRegistry,
            }),
            callerCell.row - baseCell.row,
            callerCell.col - baseCell.col,
          );
          const scope = getNamedRangeScope(namedRange);
          const evaluationSheetId = scope.kind === "worksheet"
            ? scope.sheetId
            : currentSheetId;
          const previousSheet = ctx.currentSheet;
          ctx.currentSheet = sheetIdToName[evaluationSheetId] ?? evaluationSheetId;
          resolvingDefinedNames.add(storageKey);
          try {
            return evaluate(definedNameAst, ctx);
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
      );
    },
    getCellValue(sheetName: string, row: number, col: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      if (!targetSheet || row < 0 || col < 0) return new SpreadsheetError(ErrorType.REF);
      const cell = targetSheet.cells[cellKey(row, col)];
      return cell?.value ?? null;
    },
    getCellInput(sheetName: string, row: number, col: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      if (!targetSheet || row < 0 || col < 0) return null;
      const cell = targetSheet.cells[cellKey(row, col)];
      return cell?.input ?? null;
    },
    isRowFiltered(sheetName: string, row: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      return !!sheets[sheetId]?.filteredRows?.[row];
    },
    isRowManuallyHidden(sheetName: string, row: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      return !!targetSheet?.hiddenRows?.[row]
        || isWorksheetOutlineIndexHidden(targetSheet?.rowGroups, row);
    },
    getRangeValues(sheetName: string, startRow: number, startCol: number, endRow: number, endCol: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      if (!targetSheet || startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0) return [];
      const result: CellData["value"][][] = [];
      for (let row = startRow; row <= endRow; row++) {
        const values: CellData["value"][] = [];
        for (let col = startCol; col <= endCol; col++) {
          const cell = targetSheet.cells[cellKey(row, col)];
          values.push(cell?.value ?? null);
        }
        result.push(values);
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
): FormulaResult | null {
  const expression = getFormulaExpression(formula);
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

  const anchor = getFormulaRuleAnchor(rule);
  const shiftedAst = shiftFormulaAst(ast, coord.row - anchor.row, coord.col - anchor.col);
  return evaluate(shiftedAst, buildConditionalFormulaEvalContext(sheet, coord, options));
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
  return isTruthyValue(result, options.numeric ?? numberBackend);
}

function evaluateFormulaOperandScalar(
  operand: ConditionalFormatFormulaOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellData["value"] | undefined {
  const result = evaluateConditionalFormula(operand.formula, rule, sheet, coord, options);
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
): number | null {
  if (typeof operand === "number") return Number.isFinite(operand) ? operand : null;
  const scalar = evaluateFormulaOperandScalar(operand, rule, sheet, coord, options);
  if (scalar === undefined) return null;
  const numeric = coerceScalarToNumeric(scalar, options.numeric ?? numberBackend);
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
  return coerceScalarToText(scalar, options.numeric ?? numberBackend);
}
