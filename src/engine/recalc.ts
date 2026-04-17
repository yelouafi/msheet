import type { CellData, CellValue, Worksheet } from "./core/types";
import { cellKey } from "./core/cell-address";
import { SpreadsheetError, ErrorType } from "./core/errors";
import type { ASTNode } from "./formula/ast";
import {
  canonicalizeFormulaInput,
  getFormulaExpression,
  normalizeFormulaInput,
} from "./formula/input";
import { getFunctionDefinition } from "./formula/functions";
import { tokenize } from "./formula/tokenizer";
import { parse } from "./formula/parser";
import { evaluate, EvalContext } from "./formula/evaluator";
import { materializeFormulaResult } from "./formula/reference-value";
import { extractDependencies, topologicalSort } from "./formula/dependency-graph";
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
  formulaPlan?: FormulaRecalcPlan;
  dirtyRoots?: Iterable<string>;
}

export interface FormulaRecalcPlan {
  formulas: Record<string, Record<string, ASTNode>>;
  graph: Map<string, Set<string>>;
  dependents: Map<string, Set<string>>;
  parseErrors: Record<string, Record<string, string>>;
  volatileKeys: Set<string>;
}

interface SheetNameMaps {
  sheetIdToName: Record<string, string>;
  sheetNameToId: Record<string, string>;
}

export function createEmptyFormulaRecalcPlan(): FormulaRecalcPlan {
  return {
    formulas: {},
    graph: new Map(),
    dependents: new Map(),
    parseErrors: {},
    volatileKeys: new Set(),
  };
}

function buildSheetNameMaps(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
): SheetNameMaps {
  const sheetIdToName: Record<string, string> = {};
  const sheetNameToId: Record<string, string> = {};

  for (const id of sheetOrder) {
    const sheet = sheets[id];
    if (!sheet) continue;
    sheetIdToName[id] = sheet.name;
    sheetNameToId[sheet.name] = id;
  }

  return { sheetIdToName, sheetNameToId };
}

function parseFormulaCell(cell: CellData): { ast: ASTNode } | { error: string } | null {
  const expression = getFormulaExpression(cell.input.trim());
  if (expression === null) return null;

  try {
    return { ast: parse(tokenize(expression)) };
  } catch (error) {
    return {
      error: error instanceof Error ? error.message : "Parse error",
    };
  }
}

function setFormulaPlanValue<T>(
  record: Record<string, Record<string, T>>,
  sheetId: string,
  coord: string,
  value: T,
): void {
  record[sheetId] ??= {};
  record[sheetId][coord] = value;
}

function deleteFormulaPlanValue<T>(
  record: Record<string, Record<string, T>>,
  sheetId: string,
  coord: string,
): void {
  const sheetEntries = record[sheetId];
  if (!sheetEntries) return;

  delete sheetEntries[coord];
  if (Object.keys(sheetEntries).length === 0) {
    delete record[sheetId];
  }
}

function buildQualifiedDependencies(
  ast: ASTNode,
  currentSheetName: string,
  sheetNameToId: Record<string, string>,
): Set<string> {
  const deps = new Set<string>();

  for (const dep of extractDependencies(ast, currentSheetName)) {
    const [depSheet, depCoord] = dep.split("!");
    const depSheetId = sheetNameToId[depSheet] ?? depSheet;
    deps.add(`${depSheetId}!${depCoord}`);
  }

  return deps;
}

function astContainsVolatileFunction(node: ASTNode): boolean {
  switch (node.type) {
    case "functionCall":
      if (getFunctionDefinition(node.functionId)?.volatile) {
        return true;
      }
      return node.args.some((arg) => astContainsVolatileFunction(arg));
    case "binaryOp":
      return astContainsVolatileFunction(node.left) || astContainsVolatileFunction(node.right);
    case "unaryOp":
    case "postfixOp":
      return astContainsVolatileFunction(node.operand);
    case "number":
    case "string":
    case "boolean":
    case "error":
    case "cellRef":
    case "range":
      return false;
  }
}

function addDependentEdge(
  dependents: Map<string, Set<string>>,
  dependencyKey: string,
  dependentKey: string,
): void {
  const entries = dependents.get(dependencyKey) ?? new Set<string>();
  entries.add(dependentKey);
  dependents.set(dependencyKey, entries);
}

function removeDependentEdge(
  dependents: Map<string, Set<string>>,
  dependencyKey: string,
  dependentKey: string,
): void {
  const entries = dependents.get(dependencyKey);
  if (!entries) return;
  entries.delete(dependentKey);
  if (entries.size === 0) {
    dependents.delete(dependencyKey);
  }
}

function updateGraphEntry(
  plan: FormulaRecalcPlan,
  qualifiedKey: string,
  ast: ASTNode,
  currentSheetName: string,
  sheetNameToId: Record<string, string>,
): void {
  const previousDeps = plan.graph.get(qualifiedKey);
  if (previousDeps) {
    for (const dep of previousDeps) {
      removeDependentEdge(plan.dependents, dep, qualifiedKey);
    }
  }

  const nextDeps = buildQualifiedDependencies(ast, currentSheetName, sheetNameToId);
  plan.graph.set(qualifiedKey, nextDeps);
  for (const dep of nextDeps) {
    addDependentEdge(plan.dependents, dep, qualifiedKey);
  }

  if (astContainsVolatileFunction(ast)) {
    plan.volatileKeys.add(qualifiedKey);
  } else {
    plan.volatileKeys.delete(qualifiedKey);
  }
}

function removeGraphEntry(
  plan: FormulaRecalcPlan,
  qualifiedKey: string,
): void {
  const previousDeps = plan.graph.get(qualifiedKey);
  if (previousDeps) {
    for (const dep of previousDeps) {
      removeDependentEdge(plan.dependents, dep, qualifiedKey);
    }
  }

  plan.graph.delete(qualifiedKey);
  plan.volatileKeys.delete(qualifiedKey);
}

export function rebuildFormulaRecalcPlan(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
): FormulaRecalcPlan {
  const plan = createEmptyFormulaRecalcPlan();
  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);

  for (const sheetId of sheetOrder) {
    const sheet = sheets[sheetId];
    if (!sheet) continue;

    const currentSheetName = sheetIdToName[sheetId] ?? sheetId;
    for (const [coord, cell] of Object.entries(sheet.cells)) {
      const parsed = parseFormulaCell(cell);
      if (parsed === null) continue;

      if ("error" in parsed) {
        setFormulaPlanValue(plan.parseErrors, sheetId, coord, parsed.error);
        continue;
      }

      setFormulaPlanValue(plan.formulas, sheetId, coord, parsed.ast);
      updateGraphEntry(
        plan,
        `${sheetId}!${coord}`,
        parsed.ast,
        currentSheetName,
        sheetNameToId,
      );
    }
  }

  return plan;
}

export function syncFormulaRecalcPlanCell(
  plan: FormulaRecalcPlan,
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
  sheetId: string,
  coord: string,
): void {
  deleteFormulaPlanValue(plan.formulas, sheetId, coord);
  deleteFormulaPlanValue(plan.parseErrors, sheetId, coord);
  removeGraphEntry(plan, `${sheetId}!${coord}`);

  const sheet = sheets[sheetId];
  const cell = sheet?.cells[coord];
  if (!sheet || !cell) return;

  const parsed = parseFormulaCell(cell);
  if (parsed === null) return;

  if ("error" in parsed) {
    setFormulaPlanValue(plan.parseErrors, sheetId, coord, parsed.error);
    return;
  }

  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);
  const currentSheetName = sheetIdToName[sheetId] ?? sheetId;
  setFormulaPlanValue(plan.formulas, sheetId, coord, parsed.ast);
  updateGraphEntry(
    plan,
    `${sheetId}!${coord}`,
    parsed.ast,
    currentSheetName,
    sheetNameToId,
  );
}

function buildEvaluationGraph(
  graph: Map<string, Set<string>>,
  affectedKeys: Set<string> | null,
): Map<string, Set<string>> {
  if (affectedKeys === null) {
    return graph;
  }

  const evaluationGraph = new Map<string, Set<string>>();
  for (const [key, deps] of graph) {
    if (!affectedKeys.has(key)) continue;

    const filteredDeps = new Set<string>();
    for (const dep of deps) {
      if (affectedKeys.has(dep)) {
        filteredDeps.add(dep);
      }
    }
    evaluationGraph.set(key, filteredDeps);
  }

  return evaluationGraph;
}

function collectAffectedFormulaKeys(
  plan: FormulaRecalcPlan,
  dirtyRoots: Iterable<string>,
): Set<string> {
  const affected = new Set<string>();
  const queue: string[] = [];
  const visited = new Set<string>();

  for (const key of dirtyRoots) {
    if (plan.graph.has(key)) {
      affected.add(key);
    }
    if (!visited.has(key)) {
      visited.add(key);
      queue.push(key);
    }
  }

  for (const key of plan.volatileKeys) {
    affected.add(key);
    if (!visited.has(key)) {
      visited.add(key);
      queue.push(key);
    }
  }

  for (let index = 0; index < queue.length; index++) {
    const key = queue[index];
    const dependents = plan.dependents.get(key);
    if (!dependents) continue;

    for (const dependent of dependents) {
      affected.add(dependent);
      if (!visited.has(dependent)) {
        visited.add(dependent);
        queue.push(dependent);
      }
    }
  }

  return affected;
}

function collectParseErrorKeys(
  parseErrors: Record<string, Record<string, string>>,
  dirtyRoots: Set<string> | null,
): string[] {
  if (dirtyRoots === null) {
    return Object.entries(parseErrors).flatMap(([sheetId, sheetErrors]) =>
      Object.keys(sheetErrors).map((coord) => `${sheetId}!${coord}`));
  }

  const keys: string[] = [];
  for (const key of dirtyRoots) {
    const [sheetId, coord] = key.split("!");
    if (parseErrors[sheetId]?.[coord] !== undefined) {
      keys.push(key);
    }
  }

  return keys;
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
  const formulaPlan = options.formulaPlan ?? rebuildFormulaRecalcPlan(sheets, sheetOrder);
  const { formulas, graph, parseErrors } = formulaPlan;
  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);
  const dirtyRoots = options.dirtyRoots ? new Set(options.dirtyRoots) : null;
  const dirtyAffectedFormulaKeys = dirtyRoots === null
    ? null
    : collectAffectedFormulaKeys(formulaPlan, dirtyRoots);
  const affectedFormulaKeys =
    dirtyAffectedFormulaKeys !== null && dirtyAffectedFormulaKeys.size === graph.size
      ? null
      : dirtyAffectedFormulaKeys;
  const evaluationGraph = buildEvaluationGraph(graph, affectedFormulaKeys);
  const parseErrorKeys = collectParseErrorKeys(parseErrors, dirtyRoots);

  const formulaKeysToReset = affectedFormulaKeys ?? new Set(evaluationGraph.keys());
  for (const key of formulaKeysToReset) {
    const [sheetId, coord] = key.split("!");
    const sheet = sheets[sheetId];
    if (!sheet) continue;
    const cell = sheet.cells[coord];
    if (!cell) continue;
    sheet.cells[coord] = { ...cell, value: null };
  }

  for (const key of parseErrorKeys) {
    const [sheetId, coord] = key.split("!");
    const message = parseErrors[sheetId]?.[coord];
    if (!message) continue;
    const sheet = sheets[sheetId];
    if (!sheet) continue;
    const cell = sheet.cells[coord];
    if (!cell) continue;
    sheet.cells[coord] = {
      ...cell,
      value: new SpreadsheetError(ErrorType.NAME, message),
    };
  }

  // Topological sort
  const { sorted, cycles } = topologicalSort(evaluationGraph);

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
    currentCell: undefined,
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
    getCellInput(sheetName: string, row: number, col: number): string | null {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = sheets[sheetId];
      if (!sheet) return null;
      const cell = sheet.cells[cellKey(row, col)];
      return cell?.input ?? null;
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
    const [rowPart, colPart] = coord.split(",");
    ctx.currentCell = {
      row: Number(rowPart),
      col: Number(colPart),
    };
    try {
      const newValue = materializeFormulaResult(evaluate(formula, ctx));
      sheet.cells[coord] = { ...cell, value: newValue };
    } catch {
      sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.VALUE) };
    }
  }

}
