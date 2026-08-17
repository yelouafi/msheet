import { cellKey } from "@msheet/core/cell-address";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  resolveNamedRange,
  resolveQualifiedNamedRange,
} from "@msheet/core/named-ranges";
import {
  numericToApproxNumber,
  type NumericBackend,
} from "@msheet/core/numeric";
import type {
  CellCoord,
  CellValue,
  DataValidationFormulaOperand,
} from "@msheet/core/types";
import {
  coerceScalarToNumeric,
  isTruthyValue,
} from "@msheet/formula/coercion";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { resolveNamedRangeFormulaResult } from "@msheet/formula/grid-runtime";
import { parse } from "@msheet/formula/parser";
import { materializeFormulaResult } from "@msheet/formula/reference-value";
import { tokenize } from "@msheet/formula/tokenizer";
import {
  getFormulaExpression,
  translateFormulaReferences,
} from "@msheet/formula-language";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { SpreadsheetDocumentState } from "./document-state";
import { evaluate } from "./formula/evaluator";
import { resolveStructuredReferenceFormulaResult } from "./formula/structured-references";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";

export interface DataValidationFormulaEvaluationOptions {
  document: SpreadsheetDocumentState;
  sheetId: string;
  coord: CellCoord;
  anchor: CellCoord;
  numeric: NumericBackend;
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  functionRegistry?: FormulaFunctionRegistry;
  now?: Date;
  workbookName?: string;
}

export function normalizeDataValidationFormulaOperandInput(
  input: string,
  functionRegistry?: FormulaFunctionRegistry,
): string | null {
  const formula = input.trim();
  const expression = getFormulaExpression(formula);
  if (!expression?.trim()) return null;
  try {
    parse(tokenize(expression), { functionRegistry });
  } catch {
    return null;
  }
  return formula;
}

export function evaluateDataValidationNumericOperand(
  operand: DataValidationFormulaOperand,
  options: DataValidationFormulaEvaluationOptions,
): number | null {
  const result = evaluateDataValidationFormula(operand.formula, options);
  if (result === null) return null;
  const scalar = materializeFormulaResult(result);
  if (isError(scalar)) return null;
  const numeric = coerceScalarToNumeric(scalar, options.numeric);
  if (isError(numeric)) return null;
  const value = numericToApproxNumber(numeric);
  return Number.isFinite(value) ? value : null;
}

/**
 * Evaluates an Excel-style custom validation formula. Runtime and reference
 * errors intentionally allow the input: Excel ignores validation while the
 * validation formula is in error. Other results use formula truthiness (FALSE,
 * zero, and blank reject; TRUE, non-zero numbers, and text allow).
 */
export function evaluateDataValidationCustomFormula(
  formula: string,
  options: DataValidationFormulaEvaluationOptions,
): boolean {
  const result = evaluateDataValidationFormula(formula, options);
  return result === null || isTruthyValue(result, options.numeric);
}

function evaluateDataValidationFormula(
  formula: string,
  options: DataValidationFormulaEvaluationOptions,
) {
  const translated = translateFormulaReferences(
    formula,
    options.coord.row - options.anchor.row,
    options.coord.col - options.anchor.col,
  );
  const expression = getFormulaExpression(translated);
  if (!expression?.trim()) return null;

  let ast;
  try {
    ast = parse(tokenize(expression), {
      functionRegistry: options.functionRegistry,
    });
  } catch {
    return null;
  }

  const { document } = options;
  const sheetIdToName: Record<string, string> = {};
  const sheetNameToId: Record<string, string> = {};
  for (const sheetId of document.sheetOrder) {
    const sheet = document.sheets[sheetId];
    if (!sheet) continue;
    sheetIdToName[sheetId] = sheet.name;
    sheetNameToId[sheet.name] = sheetId;
    sheetNameToId[sheetId] = sheetId;
  }
  const resolvingDefinedNames = new Set<string>();

  const ctx: EvalContext = {
    currentSheet: sheetIdToName[options.sheetId] ?? options.sheetId,
    currentCell: { ...options.coord },
    numeric: options.numeric,
    locale: options.locale,
    dateOrderPreference: options.dateOrderPreference ?? "browser",
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    now: options.now ?? new Date(),
    functionRegistry: options.functionRegistry,
    resolveDefinedName(name, qualifier) {
      const currentSheetId = sheetNameToId[ctx.currentSheet] ?? options.sheetId;
      const namedRange = qualifier
          ? resolveQualifiedNamedRange(
              document.namedRanges,
              name,
              qualifier,
              document.sheets,
              options.workbookName,
            )
        : resolveNamedRange(document.namedRanges, name, currentSheetId);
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
        const translated = translateFormulaReferences(
          namedRange.refersTo,
          callerCell.row - baseCell.row,
          callerCell.col - baseCell.col,
        );
        const definedExpression = getFormulaExpression(translated);
        if (definedExpression === null) return new SpreadsheetError(ErrorType.NAME);
        const scope = getNamedRangeScope(namedRange);
        const evaluationSheetId = scope.kind === "worksheet"
          ? scope.sheetId
          : currentSheetId;
        const previousSheet = ctx.currentSheet;
        ctx.currentSheet = sheetIdToName[evaluationSheetId] ?? evaluationSheetId;
        resolvingDefinedNames.add(storageKey);
        try {
          return evaluate(parse(tokenize(definedExpression), {
            functionRegistry: options.functionRegistry,
          }), ctx);
        } catch {
          return new SpreadsheetError(ErrorType.NAME);
        } finally {
          resolvingDefinedNames.delete(storageKey);
          ctx.currentSheet = previousSheet;
        }
      }
      return resolveNamedRangeFormulaResult(
        namedRange,
        document.sheets,
        (sheetName, startRow, startCol, endRow, endCol) => (
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol)
        ),
      );
    },
    resolveStructuredReference(reference) {
      return resolveStructuredReferenceFormulaResult(reference, {
        tables: document.tables,
        currentSheetId: options.sheetId,
        currentCell: options.coord,
        getRangeValues: (sheetName, startRow, startCol, endRow, endCol) => (
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol)
        ),
      });
    },
    getCellValue(sheetName, row, col) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = document.sheets[sheetId];
      if (!sheet || row < 0 || col < 0) return new SpreadsheetError(ErrorType.REF);
      return sheet.cells[cellKey(row, col)]?.value ?? null;
    },
    getCellInput(sheetName, row, col) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = document.sheets[sheetId];
      if (!sheet || row < 0 || col < 0) return null;
      return sheet.cells[cellKey(row, col)]?.input ?? null;
    },
    isRowFiltered(sheetName, row) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      return !!document.sheets[sheetId]?.filteredRows?.[row];
    },
    isRowManuallyHidden(sheetName, row) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = document.sheets[sheetId];
      return !!sheet?.hiddenRows?.[row]
        || isWorksheetOutlineIndexHidden(sheet?.rowGroups, row);
    },
    getRangeValues(sheetName, startRow, startCol, endRow, endCol) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = document.sheets[sheetId];
      if (!sheet || startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0) return [];
      const values: CellValue[][] = [];
      for (let row = startRow; row <= endRow; row += 1) {
        const rowValues: CellValue[] = [];
        for (let col = startCol; col <= endCol; col += 1) {
          rowValues.push(sheet.cells[cellKey(row, col)]?.value ?? null);
        }
        values.push(rowValues);
      }
      return values;
    },
  };

  return evaluate(ast, ctx);
}
