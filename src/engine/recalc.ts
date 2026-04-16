import type { CellData, CellValue, Worksheet } from "./core/types";
import { cellKey, sheetCellKey } from "./core/cell-address";
import { SpreadsheetError, ErrorType } from "./core/errors";
import type { ASTNode } from "./formula/ast";
import {
  canonicalizeFormulaInput,
  getFormulaExpression,
  normalizeFormulaInput,
} from "./formula/input";
import { tokenize } from "./formula/tokenizer";
import { parse } from "./formula/parser";
import { evaluate, EvalContext } from "./formula/evaluator";
import { buildDependencyGraph, topologicalSort } from "./formula/dependency-graph";
import { mergeCellFormats } from "./cell-format";
import { buildInferredPercentDisplayFormat } from "./display-format";
import type { NumericBackend } from "./numeric";
import {
  numberBackend,
  parseNumericInputDetailsWithSeparators,
} from "./numeric";
import type { DateOrderPreference } from "./temporal";
import { parseTemporalInput } from "./temporal";
import { resolveBooleanLiteral } from "./formula/localization";

export interface RecalculationOptions {
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
}

function applyAutoDisplayFormat(
  cell: CellData,
  displayFormat?: string,
): void {
  const hasAutoDisplayFormat = cell.format?.displayFormatSource === "auto";

  if (displayFormat) {
    if (!cell.format?.displayFormat || hasAutoDisplayFormat) {
      cell.format = mergeCellFormats(cell.format, {
        displayFormat,
        displayFormatSource: "auto",
      });
    }
    return;
  }

  if (hasAutoDisplayFormat) {
    cell.format = mergeCellFormats(cell.format, {
      displayFormat: undefined,
      displayFormatSource: undefined,
    });
  }
}

/**
 * Parse a cell's input and set its value and formula.
 * Does NOT trigger recalculation of dependents.
 */
export function parseInput(
  cell: CellData,
  numeric: NumericBackend = numberBackend,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): void {
  cell.input = normalizeFormulaInput(cell.input);
  const input = cell.input.trim();

  if (input === "") {
    cell.value = null;
    applyAutoDisplayFormat(cell);
    return;
  }

  const formulaExpression = getFormulaExpression(input);
  if (formulaExpression !== null) {
    cell.input = canonicalizeFormulaInput(cell.input, {
      locale,
      decimalSeparator,
    });
    cell.value = null;
    applyAutoDisplayFormat(cell);
    return;
  }

  // Try to parse as number
  const numericInput = parseNumericInputDetailsWithSeparators(input, {
    locale,
    decimalSeparator,
    thousandsSeparator,
  });
  if (numericInput !== null && input !== "") {
    cell.value = numericInput.value;
    applyAutoDisplayFormat(
      cell,
      numericInput.isPercent
        ? buildInferredPercentDisplayFormat(numericInput.fractionDigits)
        : undefined,
    );
    return;
  }

  const temporal = parseTemporalInput(input, locale, dateOrderPreference);
  if (temporal !== null) {
    cell.value = numeric.fromNumber(temporal.serialNumber);
    applyAutoDisplayFormat(cell);
    return;
  }

  // Try to parse as boolean
  const booleanValue = resolveBooleanLiteral(input);
  if (booleanValue !== null) {
    cell.value = booleanValue;
    applyAutoDisplayFormat(cell);
    return;
  }

  // Otherwise it's a string
  cell.value = input;
  applyAutoDisplayFormat(cell);
}

/**
 * Recalculate all formula cells across all sheets.
 * Uses topological sort to evaluate in dependency order.
 */
export function recalculate(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
  numeric: NumericBackend = numberBackend,
  options: RecalculationOptions = {},
): void {
  const formulas = collectParsedFormulas(sheets, sheetOrder);

  // Build sheet name <-> id maps
  const sheetIdToName: Record<string, string> = {};
  const sheetNameToId: Record<string, string> = {};
  for (const id of sheetOrder) {
    const name = sheets[id].name;
    sheetIdToName[id] = name;
    sheetNameToId[name] = id;
  }

  // Build dependency graph
  const graph = buildDependencyGraph(formulas, sheets, sheetIdToName, sheetNameToId);

  // Topological sort
  const { sorted, cycles } = topologicalSort(graph);

  // Mark cycles
  for (const key of cycles) {
    const [sheetId, coord] = key.split("!");
    const sheet = sheets[sheetId];
    if (sheet) {
      const cell = sheet.cells[coord];
      if (cell) {
        sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.CYCLE) };
      }
    }
  }

  const evaluationNow = options.now ?? new Date();

  // Create evaluation context
  const ctx: EvalContext = {
    currentSheet: "",
    numeric,
    locale: options.locale,
    dateOrderPreference: options.dateOrderPreference ?? "browser",
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    now: evaluationNow,
    getCellValue(sheetName: string, row: number, col: number): CellValue {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = sheets[sheetId];
      if (!sheet) return new SpreadsheetError(ErrorType.REF);
      const cell = sheet.cells[cellKey(row, col)];
      return cell?.value ?? null;
    },
    getRangeValues(sheetName: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = sheets[sheetId];
      if (!sheet) return [];
      const result: CellValue[][] = [];
      for (let r = startRow; r <= endRow; r++) {
        const row: CellValue[] = [];
        for (let c = startCol; c <= endCol; c++) {
          const cell = sheet.cells[cellKey(r, c)];
          row.push(cell?.value ?? null);
        }
        result.push(row);
      }
      return result;
    },
  };

  // Evaluate in topological order
  for (const key of sorted) {
    const [sheetId, coord] = key.split("!");
    const sheet = sheets[sheetId];
    if (!sheet) continue;
    const cell = sheet.cells[coord];
    const formula = formulas[sheetId]?.[coord];
    if (!cell || !formula) continue;

    ctx.currentSheet = sheetIdToName[sheetId];
    try {
      const newValue = evaluate(formula, ctx);
      sheet.cells[coord] = { ...cell, value: newValue };
    } catch {
      sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.VALUE) };
    }
  }

  // Also evaluate formula cells that weren't in the graph (no dependencies)
  for (const sheetId of sheetOrder) {
    const sheet = sheets[sheetId];
    const sheetFormulas = formulas[sheetId] ?? {};
    for (const [coord, formula] of Object.entries(sheetFormulas)) {
      const cell = sheet.cells[coord];
      if (cell && !graph.has(sheetCellKey(sheetId, ...coordFromKey(coord)))) {
        ctx.currentSheet = sheetIdToName[sheetId];
        try {
          const newValue = evaluate(formula, ctx);
          sheet.cells[coord] = { ...cell, value: newValue };
        } catch {
          sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.VALUE) };
        }
      }
    }
  }
}

function collectParsedFormulas(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
): Record<string, Record<string, ASTNode>> {
  const formulas: Record<string, Record<string, ASTNode>> = {};

  for (const sheetId of sheetOrder) {
    const sheet = sheets[sheetId];
    for (const [coord, cell] of Object.entries(sheet.cells)) {
      const expression = getFormulaExpression(cell.input.trim());
      if (expression === null) continue;

      try {
        const ast = parse(tokenize(expression));
        formulas[sheetId] ??= {};
        formulas[sheetId][coord] = ast;
        sheet.cells[coord] = { ...cell, value: null };
      } catch (e) {
        sheet.cells[coord] = {
          ...cell,
          value: new SpreadsheetError(
            ErrorType.NAME,
            e instanceof Error ? e.message : "Parse error",
          ),
        };
      }
    }
  }

  return formulas;
}

function coordFromKey(key: string): [number, number] {
  const [r, c] = key.split(",");
  return [parseInt(r, 10), parseInt(c, 10)];
}
