import type {
  CellCoord,
  CellData,
  CellFormat,
  CellValue,
  NamedRange,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import type { RectBounds } from "@msheet/core/bounds";
import { cellKey, parseSheetCellKey } from "@msheet/core/cell-address";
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
  translateFormulaReferences,
  type FormulaFunctionRegistry,
} from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import { evaluate, EvalContext } from "./formula/evaluator";
import { extractDependencies, topologicalSort } from "./formula/dependency-graph";
import { cloneCellFormat, mergeCellFormats } from "@msheet/core/cell-format";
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
  getNamedRangeScope,
  getNamedRangeStorageKey,
  getNamedRangeDependencyKeys,
  resolveNamedRange,
  resolveQualifiedNamedRange,
} from "@msheet/core/named-ranges";
import {
  resolveNamedRangeFormulaResult,
} from "@msheet/formula/grid-runtime";
import {
  getStructuredReferenceDependencyKeys,
  resolveStructuredReferenceFormulaResult,
} from "./formula/structured-references";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";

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
  /** Current workbook identity used to validate workbook-qualified names. */
  workbookName?: string;
}

export interface FormulaVirtualCellProvider {
  getCellData(sheetId: string, row: number, col: number): CellData | undefined;
}

export interface FormulaRecalcPlan {
  formulas: Record<string, Record<string, ASTNode>>;
  graph: Map<string, Set<string>>;
  dependents: Map<string, Set<string>>;
  parseErrors: Record<string, Record<string, string>>;
  /** Formula-plan entries changed since the previous recalculation. */
  pendingDirtyKeys: Set<string>;
  /** Formula anchors keyed by every cell that can block their current spill footprint. */
  spillDependents: Map<string, Set<string>>;
  /** Desired spill footprint cells, including blocked projections, keyed by formula anchor. */
  spillFootprints: Map<string, Set<string>>;
  /** Materialized spill children keyed by formula anchor. */
  spillChildren: Map<string, Set<string>>;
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
    pendingDirtyKeys: new Set(),
    spillDependents: new Map(),
    spillFootprints: new Map(),
    spillChildren: new Map(),
    volatileKeys: new Set(),
  };
}

/**
 * Create an owned plan that can be updated/recalculated without mutating the
 * published runtime plan. AST nodes are immutable after parsing; every mutable
 * record, map, and set owned by the plan is detached here.
 */
export function cloneFormulaRecalcPlan(
  source: FormulaRecalcPlan,
): FormulaRecalcPlan {
  return {
    formulas: Object.fromEntries(
      Object.entries(source.formulas).map(([sheetId, formulas]) => [
        sheetId,
        { ...formulas },
      ]),
    ),
    graph: new Map(
      [...source.graph].map(([key, dependencies]) => [
        key,
        new Set(dependencies),
      ]),
    ),
    dependents: new Map(
      [...source.dependents].map(([key, dependents]) => [
        key,
        new Set(dependents),
      ]),
    ),
    parseErrors: Object.fromEntries(
      Object.entries(source.parseErrors).map(([sheetId, errors]) => [
        sheetId,
        { ...errors },
      ]),
    ),
    pendingDirtyKeys: new Set(source.pendingDirtyKeys),
    spillDependents: new Map(
      [...source.spillDependents].map(([key, dependents]) => [
        key,
        new Set(dependents),
      ]),
    ),
    spillFootprints: new Map(
      [...source.spillFootprints].map(([key, footprint]) => [
        key,
        new Set(footprint),
      ]),
    ),
    spillChildren: new Map(
      [...source.spillChildren].map(([key, children]) => [
        key,
        new Set(children),
      ]),
    ),
    volatileKeys: new Set(source.volatileKeys),
  };
}

function setsEqual(left: ReadonlySet<string> | undefined, right: ReadonlySet<string>): boolean {
  if (!left || left.size !== right.size) return !left && right.size === 0;
  for (const value of left) {
    if (!right.has(value)) return false;
  }
  return true;
}

function removeSpillDependentEdge(
  plan: FormulaRecalcPlan,
  dependencyKey: string,
  anchorKey: string,
): void {
  const anchors = plan.spillDependents.get(dependencyKey);
  if (!anchors) return;
  anchors.delete(anchorKey);
  if (anchors.size === 0) plan.spillDependents.delete(dependencyKey);
}

function createSpillFootprintKeys(anchorKey: string, bounds: RectBounds | null): Set<string> {
  const keys = new Set<string>();
  if (!bounds) return keys;
  if (!anchorKey.includes("!")) return keys;
  const [sheetId, anchorCoord] = parseSheetCellKey(anchorKey);
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const coord = cellKey(row, col);
      if (coord !== anchorCoord) keys.add(`${sheetId}!${coord}`);
    }
  }
  return keys;
}

function setTrackedSpillProjection(
  plan: FormulaRecalcPlan,
  anchorKey: string,
  projection: { bounds: RectBounds | null; projected: boolean },
): boolean {
  const previousFootprint = plan.spillFootprints.get(anchorKey);
  for (const dependencyKey of previousFootprint ?? []) {
    removeSpillDependentEdge(plan, dependencyKey, anchorKey);
  }

  const footprint = createSpillFootprintKeys(anchorKey, projection.bounds);
  if (footprint.size > 0) {
    plan.spillFootprints.set(anchorKey, footprint);
    for (const dependencyKey of footprint) {
      const anchors = plan.spillDependents.get(dependencyKey) ?? new Set<string>();
      anchors.add(anchorKey);
      plan.spillDependents.set(dependencyKey, anchors);
    }
  } else {
    plan.spillFootprints.delete(anchorKey);
  }

  const previousChildren = plan.spillChildren.get(anchorKey);
  const children = projection.projected ? new Set(footprint) : new Set<string>();
  if (children.size > 0) {
    plan.spillChildren.set(anchorKey, children);
  } else {
    plan.spillChildren.delete(anchorKey);
  }
  return !setsEqual(previousChildren, children);
}

function seedTrackedSpillProjection(
  plan: FormulaRecalcPlan,
  sheetId: string,
  coord: string,
  cell: CellData,
): void {
  if (cell.spill?.kind !== "anchor") return;
  const anchor = parseCellCoord(coord);
  if (!anchor) return;
  setTrackedSpillProjection(plan, `${sheetId}!${coord}`, {
    bounds: {
      topLeft: anchor,
      bottomRight: {
        row: anchor.row + cell.spill.height - 1,
        col: anchor.col + cell.spill.width - 1,
      },
    },
    projected: true,
  });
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
  functionRegistry?: FormulaFunctionRegistry,
  resolvingNames: ReadonlySet<string> = new Set(),
  workbookName?: string,
): Set<string> {
  const deps = new Set<string>();
  const currentSheetId = sheetNameToId[currentSheetName] ?? currentSheetName;

  for (const dep of extractDependencies(ast, currentSheetName, {
    resolveDefinedName(name, qualifier) {
      const namedRange = qualifier
        ? resolveQualifiedNamedRange(
            namedRanges,
            name,
            qualifier,
            sheets,
            workbookName,
          )
        : resolveNamedRange(namedRanges, name, currentSheetId);
      if (!namedRange?.refersTo) {
        return getNamedRangeDependencyKeys(namedRange, sheets);
      }
      const storageKey = getNamedRangeStorageKey(
        namedRange.name,
        getNamedRangeScope(namedRange),
      );
      if (resolvingNames.has(storageKey)) return [];
      const baseCell = namedRange.baseCell ?? namedRange.start;
      const callerCell = currentCell ?? baseCell;
      const translated = translateFormulaReferences(
        namedRange.refersTo,
        callerCell.row - baseCell.row,
        callerCell.col - baseCell.col,
      );
      const expression = getFormulaExpression(translated);
      if (expression === null) return [];
      let definedNameAst: ASTNode;
      try {
        definedNameAst = parse(tokenize(expression), { functionRegistry });
      } catch {
        return [];
      }
      const scope = getNamedRangeScope(namedRange);
      const evaluationSheetId = scope.kind === "worksheet"
        ? scope.sheetId
        : currentSheetId;
      const evaluationSheetName = sheets[evaluationSheetId]?.name ?? evaluationSheetId;
      return buildQualifiedDependencies(
        definedNameAst,
        evaluationSheetName,
        sheetNameToId,
        sheets,
        namedRanges,
        tables,
        callerCell,
        functionRegistry,
        new Set([...resolvingNames, storageKey]),
        workbookName,
      );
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
    const [depSheet, depCoord] = parseSheetCellKey(dep);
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
    case "union":
      return node.areas.some((area) => (
        astContainsVolatileFunction(area, functionRegistry)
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
  workbookName?: string,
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
    parseCellCoord(parseSheetCellKey(qualifiedKey)[1]),
    functionRegistry,
    new Set(),
    workbookName,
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
  workbookName?: string,
): FormulaRecalcPlan {
  const plan = createEmptyFormulaRecalcPlan();
  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);

  for (const sheetId of sheetOrder) {
    const sheet = sheets[sheetId];
    if (!sheet) continue;

    const currentSheetName = sheetIdToName[sheetId] ?? sheetId;
    for (const [coord, cell] of Object.entries(sheet.cells)) {
      seedTrackedSpillProjection(plan, sheetId, coord, cell);
      const parsed = parseFormulaCell(cell, functionRegistry);
      if (parsed === null) continue;

      if ("error" in parsed) {
        setFormulaPlanValue(plan.parseErrors, sheetId, coord, parsed.error);
        continue;
      }

      setFormulaPlanValue(plan.formulas, sheetId, coord, parsed.ast);
      plan.pendingDirtyKeys.add(`${sheetId}!${coord}`);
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
        workbookName,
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
  workbookName?: string,
): void {
  plan.pendingDirtyKeys.add(`${sheetId}!${coord}`);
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
    workbookName,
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
    const [sheetId, coord] = parseSheetCellKey(key);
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

export interface CellInputDataOptions {
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  format?: CellFormat;
  formulaMode?: "user" | "canonical";
  functionLanguage?: string;
  functionRegistry?: FormulaFunctionRegistry;
  locale?: string;
  numericBackend?: NumericBackend;
  thousandsSeparator?: string;
}

/**
 * Creates detached cell data using the workbook input semantics without
 * mutating a document. This is safe to run in a preparation worker.
 */
export function createCellDataFromInput(
  input: string,
  options: CellInputDataOptions = {},
): CellData {
  const cell: CellData = {
    input,
    value: null,
  };
  const format = cloneCellFormat(options.format);
  if (format) cell.format = format;
  parseInput(
    cell,
    options.numericBackend ?? numberBackend,
    options.locale,
    options.dateOrderPreference,
    options.decimalSeparator,
    options.thousandsSeparator,
    options.functionLanguage,
    options.formulaMode,
    options.functionRegistry,
  );
  return cell;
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

  if (cell.input === "") {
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
  cell.value = cell.input;
  cell.source = { kind: "text" };
  applyAutoDisplayFormat(cell);
}

interface DirtyFormulaSelection {
  cleanupKeys: Set<string>;
  evaluationKeys: Set<string>;
}

function hasFormulaParseError(plan: FormulaRecalcPlan, qualifiedKey: string): boolean {
  const [sheetId, coord] = parseSheetCellKey(qualifiedKey);
  return plan.parseErrors[sheetId]?.[coord] !== undefined;
}

function collectDirtyFormulaSelection(
  plan: FormulaRecalcPlan,
  dirtyRoots: Iterable<string>,
): DirtyFormulaSelection {
  const cleanupKeys = new Set<string>();
  const evaluationKeys = new Set<string>();
  const pending = [...dirtyRoots, ...plan.pendingDirtyKeys, ...plan.volatileKeys];
  const visited = new Set<string>();

  for (let index = 0; index < pending.length; index += 1) {
    const key = pending[index]!;
    if (visited.has(key)) continue;
    visited.add(key);

    if (plan.graph.has(key) || hasFormulaParseError(plan, key)) {
      evaluationKeys.add(key);
      cleanupKeys.add(key);
    } else if (plan.spillFootprints.has(key) || plan.spillChildren.has(key)) {
      cleanupKeys.add(key);
    }

    for (const dependent of plan.dependents.get(key) ?? []) {
      if (!visited.has(dependent)) pending.push(dependent);
    }
    for (const dependent of plan.spillDependents.get(key) ?? []) {
      if (!visited.has(dependent)) pending.push(dependent);
    }
  }

  return { cleanupKeys, evaluationKeys };
}

function clearTrackedFormulaSpill(
  plan: FormulaRecalcPlan,
  sheets: Record<string, Worksheet>,
  anchorKey: string,
): void {
  const [anchorSheetId, anchorCoordKey] = parseSheetCellKey(anchorKey);
  const anchorCoord = parseCellCoord(anchorCoordKey);
  if (!anchorCoord) return;

  for (const childKey of plan.spillChildren.get(anchorKey) ?? []) {
    const [childSheetId, childCoordKey] = parseSheetCellKey(childKey);
    if (childSheetId !== anchorSheetId) continue;
    const child = sheets[childSheetId]?.cells[childCoordKey];
    if (
      child?.spill?.kind !== "child"
      || child.spill.anchor.row !== anchorCoord.row
      || child.spill.anchor.col !== anchorCoord.col
    ) {
      continue;
    }
    if (child.format) {
      sheets[childSheetId]!.cells[childCoordKey] = {
        input: "",
        value: null,
        format: child.format,
      };
    } else {
      delete sheets[childSheetId]!.cells[childCoordKey];
    }
  }

  const anchor = sheets[anchorSheetId]?.cells[anchorCoordKey];
  if (anchor?.spill?.kind === "anchor") {
    const nextAnchor = { ...anchor };
    delete nextAnchor.spill;
    sheets[anchorSheetId]!.cells[anchorCoordKey] = nextAnchor;
  }
}

function resetTrackedSpillProjections(plan: FormulaRecalcPlan): void {
  plan.spillDependents.clear();
  plan.spillFootprints.clear();
  plan.spillChildren.clear();
}

/**
 * Recalculate the selected formula cells in dependency order. A null selection
 * preserves the full-recalculation behavior used for structural mutations.
 */
function recalculateOnce(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
  numeric: NumericBackend = numberBackend,
  options: Omit<RecalculationOptions, "formulaPlan" | "dirtyRoots">,
  formulaPlan: FormulaRecalcPlan,
  selection: DirtyFormulaSelection | null,
): boolean {
  const { formulas, graph, parseErrors } = formulaPlan;
  const { sheetIdToName, sheetNameToId } = buildSheetNameMaps(sheets, sheetOrder);
  const namedRanges = options.namedRanges ?? {};
  const tables = options.tables ?? {};
  const evaluationGraph = selection === null
    ? graph
    : new Map(
        [...graph]
          .filter(([key]) => selection.evaluationKeys.has(key)),
      );
  const parseErrorKeys = collectParseErrorKeys(
    parseErrors,
    selection?.evaluationKeys ?? null,
  );
  let spillTopologyChanged = false;

  if (selection === null) {
    for (const sheet of Object.values(sheets)) {
      clearSheetSpills(sheet);
    }
    resetTrackedSpillProjections(formulaPlan);
  } else {
    for (const key of selection.cleanupKeys) {
      clearTrackedFormulaSpill(formulaPlan, sheets, key);
      if (!graph.has(key)) {
        spillTopologyChanged = setTrackedSpillProjection(
          formulaPlan,
          key,
          { bounds: null, projected: false },
        ) || spillTopologyChanged;
      }
    }
  }

  for (const key of evaluationGraph.keys()) {
    const [sheetId, coord] = parseSheetCellKey(key);
    const sheet = sheets[sheetId];
    if (!sheet) continue;
    const cell = sheet.cells[coord];
    if (!cell) continue;
    sheet.cells[coord] = { ...cell, value: null };
  }

  for (const key of parseErrorKeys) {
    const [sheetId, coord] = parseSheetCellKey(key);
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
    spillTopologyChanged = setTrackedSpillProjection(
      formulaPlan,
      key,
      { bounds: null, projected: false },
    ) || spillTopologyChanged;
  }

  // Topological sort
  const { sorted, cycles } = topologicalSort(evaluationGraph);

  // Mark cycles
  for (const key of cycles) {
    const [sheetId, coord] = parseSheetCellKey(key);
    const sheet = sheets[sheetId];
    if (sheet) {
      const cell = sheet.cells[coord];
      if (cell) {
        sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.CYCLE) };
        spillTopologyChanged = setTrackedSpillProjection(
          formulaPlan,
          key,
          { bounds: null, projected: false },
        ) || spillTopologyChanged;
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
  const resolvingDefinedNames = new Set<string>();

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
    resolveDefinedName(name: string, qualifier?: string) {
      const currentSheetId = sheetNameToId[ctx.currentSheet] ?? ctx.currentSheet;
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
        const translated = translateFormulaReferences(
          namedRange.refersTo,
          callerCell.row - baseCell.row,
          callerCell.col - baseCell.col,
        );
        const expression = getFormulaExpression(translated);
        if (expression === null) return new SpreadsheetError(ErrorType.NAME);
        let definedNameAst: ASTNode;
        try {
          definedNameAst = parse(tokenize(expression), {
            functionRegistry: options.functionRegistry,
          });
        } catch {
          return new SpreadsheetError(ErrorType.NAME);
        }
        const previousSheet = ctx.currentSheet;
        const previousCell = ctx.currentCell;
        const scope = getNamedRangeScope(namedRange);
        const evaluationSheetId = scope.kind === "worksheet"
          ? scope.sheetId
          : currentSheetId;
        ctx.currentSheet = sheetIdToName[evaluationSheetId] ?? evaluationSheetId;
        ctx.currentCell = callerCell;
        resolvingDefinedNames.add(storageKey);
        try {
          return evaluate(definedNameAst, ctx);
        } finally {
          resolvingDefinedNames.delete(storageKey);
          ctx.currentSheet = previousSheet;
          ctx.currentCell = previousCell;
        }
      }
      return resolveNamedRangeFormulaResult(
        namedRange,
        sheets,
        (sheetName, startRow, startCol, endRow, endCol) =>
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol),
      );
    },
    resolveDefinedNameExpression(name: string, qualifier?: string) {
      const currentSheetId = sheetNameToId[ctx.currentSheet] ?? ctx.currentSheet;
      const namedRange = qualifier
        ? resolveQualifiedNamedRange(
            namedRanges,
            name,
            qualifier,
            sheets,
            options.workbookName,
          )
        : resolveNamedRange(namedRanges, name, currentSheetId);
      if (!namedRange?.refersTo) return undefined;
      const baseCell = namedRange.baseCell ?? namedRange.start;
      const callerCell = ctx.currentCell ?? baseCell;
      const translated = translateFormulaReferences(
        namedRange.refersTo,
        callerCell.row - baseCell.row,
        callerCell.col - baseCell.col,
      );
      const expression = getFormulaExpression(translated);
      if (expression === null) return undefined;
      try {
        const scope = getNamedRangeScope(namedRange);
        const evaluationSheetId = scope.kind === "worksheet"
          ? scope.sheetId
          : currentSheetId;
        return {
          node: parse(tokenize(expression), {
            functionRegistry: options.functionRegistry,
          }),
          currentSheet: sheetIdToName[evaluationSheetId] ?? evaluationSheetId,
          currentCell: { ...callerCell },
        };
      } catch {
        return undefined;
      }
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
      const sheet = sheets[sheetId];
      return !!sheet?.hiddenRows?.[row]
        || isWorksheetOutlineIndexHidden(sheet?.rowGroups, row);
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
    const [sheetId, coord] = parseSheetCellKey(key);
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
        onSpillProjection: (projection) => {
          spillTopologyChanged = setTrackedSpillProjection(
            formulaPlan,
            key,
            projection,
          ) || spillTopologyChanged;
        },
      });
    } catch {
      sheet.cells[coord] = { ...cell, value: new SpreadsheetError(ErrorType.VALUE) };
      spillTopologyChanged = setTrackedSpillProjection(
        formulaPlan,
        key,
        { bounds: null, projected: false },
      ) || spillTopologyChanged;
    }
  }
  return spillTopologyChanged;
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
      options.workbookName,
    );

  if (options.dirtyRoots !== undefined) {
    const selection = collectDirtyFormulaSelection(formulaPlan, options.dirtyRoots);
    if (selection.evaluationKeys.size === 0 && selection.cleanupKeys.size === 0) {
      formulaPlan.pendingDirtyKeys.clear();
      return formulaPlan;
    }
    const spillTopologyChanged = recalculateOnce(
      sheets,
      sheetOrder,
      numeric,
      options,
      formulaPlan,
      selection,
    );
    formulaPlan.pendingDirtyKeys.clear();
    if (!spillTopologyChanged) return formulaPlan;

    // Spill aliases participate in dependency extraction. Rebuild only when a
    // targeted evaluation changed which cells are materialized as children.
    formulaPlan = rebuildFormulaRecalcPlan(
      sheets,
      sheetOrder,
      namedRanges,
      options.functionRegistry,
      tables,
      options.workbookName,
    );
  }

  let previousAliasSignature = getSpillAliasSignature(sheets, sheetOrder);

  for (let pass = 0; pass < 3; pass++) {
    recalculateOnce(sheets, sheetOrder, numeric, options, formulaPlan, null);

    const nextAliasSignature = getSpillAliasSignature(sheets, sheetOrder);
    if (nextAliasSignature === previousAliasSignature) {
      formulaPlan.pendingDirtyKeys.clear();
      return formulaPlan;
    }

    previousAliasSignature = nextAliasSignature;
    formulaPlan = rebuildFormulaRecalcPlan(
      sheets,
      sheetOrder,
      namedRanges,
      options.functionRegistry,
      tables,
      options.workbookName,
    );
  }

  formulaPlan.pendingDirtyKeys.clear();
  return formulaPlan;
}
