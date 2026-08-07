import type {
  CellCoord,
  CellData,
  CellValue,
  NamedRange,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import type { ASTNode } from "@msheet/formula/ast";
import type { FormulaPivotDataRequest } from "@msheet/formula/eval-context";
import {
  canonicalizeFormulaInput,
  getFunctionDefinition,
  getFormulaExpression,
  normalizeFormulaInput,
  parse,
  refreshCommittedCellInput,
  type FormulaFunctionRegistry,
} from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import { evaluate, EvalContext } from "./formula/evaluator";
import { extractDependencies, topologicalSort } from "./formula/dependency-graph";
import { mergeCellFormats } from "@msheet/core/cell-format";
import { buildInferredPercentDisplayFormat } from "@msheet/formula/display-format";
import type { NumericBackend } from "@msheet/core/numeric";
import {
  numberBackend,
  parseNumericInputDetailsWithSeparators,
} from "@msheet/core/numeric";
import type { DateOrderPreference } from "@msheet/core/temporal";
import { parseTemporalInput } from "@msheet/core/temporal";
import { resolveBooleanLiteral } from "@msheet/formula/localization";
import {
  clearSheetSpills,
  getSpillAliasSignature,
  projectFormulaResult,
} from "./spill";
import {
  getNamedRangeDependencyKeys,
  normalizeNamedRangeKey,
} from "@msheet/core/named-ranges";
import {
  resolveNamedRangeFormulaResult,
} from "@msheet/formula/grid-runtime";
import {
  getStructuredReferenceDependencyKeys,
  resolveStructuredReferenceFormulaResult,
} from "./formula/structured-references";

export interface RecalculationOptions {
  locale?: string;
  functionLanguage?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  namedRanges?: Record<string, NamedRange>;
  tables?: Record<string, SpreadsheetTable>;
  formulaPlan?: FormulaRecalcPlan;
  dirtyRoots?: Iterable<string>;
  functionRegistry?: FormulaFunctionRegistry;
  virtualCellProvider?: FormulaVirtualCellProvider;
  resolvePivotData?: (request: FormulaPivotDataRequest) => CellValue;
}

export interface FormulaVirtualCellProvider {
  getCellData(sheetId: string, row: number, col: number): CellData | undefined;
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

function parseFormulaCell(
  cell: CellData,
  functionRegistry?: FormulaFunctionRegistry,
): { ast: ASTNode } | { error: string } | null {
  const expression = getFormulaExpression(cell.input.trim());
  if (expression === null) return null;

  try {
    return { ast: parse(tokenize(expression), { functionRegistry }) };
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
  sheets: Record<string, Worksheet>,
  namedRanges: Record<string, NamedRange>,
  tables: Record<string, SpreadsheetTable>,
  currentCell: CellCoord | undefined,
): Set<string> {
  const deps = new Set<string>();
  const currentSheetId = sheetNameToId[currentSheetName] ?? currentSheetName;

  for (const dep of extractDependencies(ast, currentSheetName, {
    resolveDefinedName(name) {
      return getNamedRangeDependencyKeys(namedRanges[normalizeNamedRangeKey(name)], sheets);
    },
    resolveStructuredReference(reference) {
      return getStructuredReferenceDependencyKeys(reference, {
        tables,
        currentSheetId,
        currentCell,
      });
    },
    currentCell,
  })) {
    const [depSheet, depCoord] = dep.split("!");
    const depSheetId = sheetNameToId[depSheet] ?? depSheet;
    const spillCell = sheets[depSheetId]?.cells[depCoord];
    if (spillCell?.spill?.kind === "child") {
      deps.add(`${depSheetId}!${cellKey(spillCell.spill.anchor.row, spillCell.spill.anchor.col)}`);
      continue;
    }
    deps.add(`${depSheetId}!${depCoord}`);
  }

  return deps;
}

function parseCellCoord(coord: string): CellCoord | undefined {
  const [rowPart, colPart] = coord.split(",");
  const row = Number(rowPart);
  const col = Number(colPart);
  if (!Number.isInteger(row) || !Number.isInteger(col)) return undefined;
  return { row, col };
}

function astContainsVolatileFunction(
  node: ASTNode,
  functionRegistry?: FormulaFunctionRegistry,
): boolean {
  switch (node.type) {
    case "functionCall":
      if (getFunctionDefinition(node.functionId, { functionRegistry })?.volatile) {
        return true;
      }
      return node.args.some((arg) => astContainsVolatileFunction(arg, functionRegistry));
    case "binaryOp":
      return (
        astContainsVolatileFunction(node.left, functionRegistry)
        || astContainsVolatileFunction(node.right, functionRegistry)
      );
    case "referenceRange":
      return astContainsVolatileFunction(node.end, functionRegistry);
    case "unaryOp":
    case "postfixOp":
      return astContainsVolatileFunction(node.operand, functionRegistry);
    case "call":
      return (
        astContainsVolatileFunction(node.callee, functionRegistry)
        || node.args.some((arg) => astContainsVolatileFunction(arg, functionRegistry))
      );
    case "arrayConstant":
      return node.rows.some((row) => (
        row.some((element) => astContainsVolatileFunction(element, functionRegistry))
      ));
    case "number":
    case "string":
    case "boolean":
    case "omitted":
    case "name":
    case "structuredReference":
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
  sheets: Record<string, Worksheet>,
  namedRanges: Record<string, NamedRange>,
  tables: Record<string, SpreadsheetTable>,
  functionRegistry?: FormulaFunctionRegistry,
): void {
  const previousDeps = plan.graph.get(qualifiedKey);
  if (previousDeps) {
    for (const dep of previousDeps) {
      removeDependentEdge(plan.dependents, dep, qualifiedKey);
    }
  }

  const nextDeps = buildQualifiedDependencies(
    ast,
    currentSheetName,
    sheetNameToId,
    sheets,
    namedRanges,
    tables,
    parseCellCoord(qualifiedKey.split("!")[1] ?? ""),
  );
  plan.graph.set(qualifiedKey, nextDeps);
  for (const dep of nextDeps) {
    addDependentEdge(plan.dependents, dep, qualifiedKey);
  }

  if (astContainsVolatileFunction(ast, functionRegistry)) {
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
  namedRanges: Record<string, NamedRange> = {},
  functionRegistry?: FormulaFunctionRegistry,
  tables: Record<string, SpreadsheetTable> = {},
): FormulaRecalcPlan {
  const plan = createEmptyFormulaRecalcPlan();
  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);

  for (const sheetId of sheetOrder) {
    const sheet = sheets[sheetId];
    if (!sheet) continue;

    const currentSheetName = sheetIdToName[sheetId] ?? sheetId;
    for (const [coord, cell] of Object.entries(sheet.cells)) {
      const parsed = parseFormulaCell(cell, functionRegistry);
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
        sheets,
        namedRanges,
        tables,
        functionRegistry,
      );
    }
  }

  return plan;
}

export function syncFormulaRecalcPlanCell(
  plan: FormulaRecalcPlan,
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
  namedRanges: Record<string, NamedRange>,
  tables: Record<string, SpreadsheetTable>,
  sheetId: string,
  coord: string,
  functionRegistry?: FormulaFunctionRegistry,
): void {
  deleteFormulaPlanValue(plan.formulas, sheetId, coord);
  deleteFormulaPlanValue(plan.parseErrors, sheetId, coord);
  removeGraphEntry(plan, `${sheetId}!${coord}`);

  const sheet = sheets[sheetId];
  const cell = sheet?.cells[coord];
  if (!sheet || !cell) return;

  const parsed = parseFormulaCell(cell, functionRegistry);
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
    sheets,
    namedRanges,
    tables,
    functionRegistry,
  );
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
  functionLanguage?: string,
  formulaMode: "user" | "canonical" = "user",
  functionRegistry?: FormulaFunctionRegistry,
): void {
  cell.input = normalizeFormulaInput(cell.input);
  const input = cell.input.trim();

  if (input === "") {
    cell.value = null;
    cell.source = undefined;
    applyAutoDisplayFormat(cell);
    return;
  }

  const formulaExpression = getFormulaExpression(input);
  if (formulaExpression !== null) {
    cell.input = formulaMode === "canonical"
      ? canonicalizeFormulaInput(cell.input, {
          decimalSeparator: ".",
          functionRegistry,
        })
      : canonicalizeFormulaInput(cell.input, {
          locale,
          functionLanguage,
          decimalSeparator,
          functionRegistry,
        });
    cell.value = null;
    cell.source = { kind: "formula" };
    applyAutoDisplayFormat(cell);
    return;
  }

  const firstChar = input[0] ?? "";
  const couldBeNumeric = (
    (firstChar >= "0" && firstChar <= "9")
    || firstChar === "+"
    || firstChar === "-"
    || firstChar === "."
    || firstChar === ","
    || (decimalSeparator !== "" && firstChar === decimalSeparator)
  );

  // Numeric parsing uses whole-string regular expressions. Most spreadsheet
  // text cannot be numeric based on its first character, so avoid sending long
  // prose through that path.
  const numericInput = couldBeNumeric
    ? parseNumericInputDetailsWithSeparators(input, {
        locale,
        decimalSeparator,
        thousandsSeparator,
      })
    : null;
  if (numericInput !== null && input !== "") {
    cell.value = numericInput.value;
    cell.source = {
      kind: "number",
      fractionDigits: numericInput.fractionDigits,
      isPercent: numericInput.isPercent,
    };
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    applyAutoDisplayFormat(
      cell,
      numericInput.isPercent
        ? buildInferredPercentDisplayFormat(numericInput.fractionDigits)
        : undefined,
    );
    return;
  }

  // All supported date/time syntaxes are short and contain a digit, including
  // month-name dates. This keeps long text cells away from temporal regexes.
  const couldBeTemporal = input.length <= 64 && /\d/.test(input);
  const temporal = couldBeTemporal
    ? parseTemporalInput(input, locale, dateOrderPreference)
    : null;
  if (temporal !== null) {
    cell.value = numeric.fromNumber(temporal.serialNumber);
    cell.source = {
      kind: "temporal",
      temporalKind: temporal.kind,
    };
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    applyAutoDisplayFormat(cell);
    return;
  }

  // Try to parse as boolean
  const booleanValue = resolveBooleanLiteral(input);
  if (booleanValue !== null) {
    cell.value = booleanValue;
    cell.source = { kind: "boolean" };
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    applyAutoDisplayFormat(cell);
    return;
  }

  // Otherwise it's a string
  cell.value = input;
  cell.source = { kind: "text" };
  applyAutoDisplayFormat(cell);
}

/**
 * Recalculate all formula cells across all sheets.
 * Uses topological sort to evaluate in dependency order.
 */
function recalculateOnce(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
  numeric: NumericBackend = numberBackend,
  options: Omit<RecalculationOptions, "formulaPlan" | "dirtyRoots">,
  formulaPlan: FormulaRecalcPlan,
): void {
  const { formulas, graph, parseErrors } = formulaPlan;
  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);
  const namedRanges = options.namedRanges ?? {};
  const tables = options.tables ?? {};
  const evaluationGraph = graph;
  const parseErrorKeys = collectParseErrorKeys(parseErrors, null);

  for (const sheet of Object.values(sheets)) {
    clearSheetSpills(sheet);
  }

  for (const key of evaluationGraph.keys()) {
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
  const getResolvedCellData = (
    sheetId: string,
    row: number,
    col: number,
  ): CellData | undefined => (
    options.virtualCellProvider?.getCellData(sheetId, row, col)
    ?? sheets[sheetId]?.cells[cellKey(row, col)]
  );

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
    functionRegistry: options.functionRegistry,
    resolvePivotData: options.resolvePivotData,
    resolveDefinedName(name: string) {
      return resolveNamedRangeFormulaResult(
        namedRanges[normalizeNamedRangeKey(name)],
        sheets,
        (sheetName, startRow, startCol, endRow, endCol) =>
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol),
      );
    },
    resolveStructuredReference(reference) {
      const currentSheetId = sheetNameToId[ctx.currentSheet] ?? ctx.currentSheet;
      return resolveStructuredReferenceFormulaResult(reference, {
        tables,
        currentSheetId,
        currentCell: ctx.currentCell,
        getRangeValues: (sheetName, startRow, startCol, endRow, endCol) =>
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol),
      });
    },
    getCellValue(sheetName: string, row: number, col: number): CellValue {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = sheets[sheetId];
      if (!sheet) return new SpreadsheetError(ErrorType.REF);
      const cell = getResolvedCellData(sheetId, row, col);
      return cell?.value ?? null;
    },
    getCellInput(sheetName: string, row: number, col: number): string | null {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = sheets[sheetId];
      if (!sheet) return null;
      const cell = getResolvedCellData(sheetId, row, col);
      return cell?.input ?? null;
    },
    isRowFiltered(sheetName: string, row: number): boolean {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      return !!sheets[sheetId]?.filteredRows?.[row];
    },
    isRowManuallyHidden(sheetName: string, row: number): boolean {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      return !!sheets[sheetId]?.hiddenRows?.[row];
    },
    getRangeValues(sheetName: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const sheet = sheets[sheetId];
      if (!sheet) return [];
      const result: CellValue[][] = [];
      for (let r = startRow; r <= endRow; r++) {
        const row: CellValue[] = [];
        for (let c = startCol; c <= endCol; c++) {
          const cell = getResolvedCellData(sheetId, r, c);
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
      const result = evaluate(formula, ctx);
      projectFormulaResult(sheet, ctx.currentCell, cell, result, {
        isCellBlocked: (row, col) => (
          options.virtualCellProvider?.getCellData(sheetId, row, col) !== undefined
        ),
      });
    } catch {
      sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.VALUE) };
    }
  }
}

export function recalculate(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
  numeric: NumericBackend = numberBackend,
  options: RecalculationOptions = {},
): FormulaRecalcPlan {
  const namedRanges = options.namedRanges ?? {};
  const tables = options.tables ?? {};
  let formulaPlan = options.formulaPlan
    ?? rebuildFormulaRecalcPlan(
      sheets,
      sheetOrder,
      namedRanges,
      options.functionRegistry,
      tables,
    );
  let previousAliasSignature = getSpillAliasSignature(sheets, sheetOrder);

  for (let pass = 0; pass < 3; pass++) {
    recalculateOnce(sheets, sheetOrder, numeric, options, formulaPlan);

    const nextAliasSignature = getSpillAliasSignature(sheets, sheetOrder);
    if (nextAliasSignature === previousAliasSignature) {
      return formulaPlan;
    }

    previousAliasSignature = nextAliasSignature;
    formulaPlan = rebuildFormulaRecalcPlan(
      sheets,
      sheetOrder,
      namedRanges,
      options.functionRegistry,
      tables,
    );
  }

  return formulaPlan;
}
