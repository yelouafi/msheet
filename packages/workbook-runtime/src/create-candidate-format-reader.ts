import {readSheetFilteredRows, readSheetFilterMode} from "./read-sheet-filtered-rows";
import {readEffectiveAuthoredFormat} from "./features/authored-format-base";
import {projectRuleRangeToGrid} from "./features/grid-rule-ranges";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {colorSpecsEqual} from "@msheet/core/colors";
import {DEFAULT_CELL_HYPERLINK_TEXT_COLOR} from "@msheet/core/cell-format";
import {resolveCellFormat} from "./model/resolved-format";
import {readEnvironmentNumeric} from "./formula-environment";
import type { CellData } from "@msheet/core/types";
import { createPivotRuleFormulaReader } from "./features/pivot-rule-formula-reader";
import type { ConditionalFormatEvaluationOptions } from "@msheet/conditional-formatting";
import { createNameFormulaReader } from "./features/name-formula-reader";
import { createRuleFormulaBindingReader, type RuleFormulaBindingEntry } from "./features/rule-formula-binding-reader";
import { createConditionalFormatEvaluationCache, getConditionalFormatPatch, prepareConditionalFormatRules } from "@msheet/conditional-formatting";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { normalizeBounds } from "@msheet/core/bounds";
import type { DeepReadonly } from "@msheet/core/readonly";
import { getSpreadsheetTableCellStyle, resolveSpreadsheetTableCellFormat } from "@msheet/core/table-cell-style";
import type { CellCoord, CellRange, ConditionalFormatRule, SpreadsheetTable, Worksheet } from "@msheet/core/types";
import { resolveStructuredReferenceBounds, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { StructuredReferenceNode } from "@msheet/formula/ast";
import { lastCandidateRow, readCandidateCell, readCandidateDomainCell } from "./features/candidate-cell";
import { detachData } from "./internal/detach-data";
import { createEvaluationRandom } from "./internal/evaluation-random";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, DEFAULT_CALCULATION_LIMITS, type CalculationBudget, type CalculationLimits, type CumulativeCalculationLimit } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";

/** Budget-free preparation for one immutable workbook. Readers retain only a
 * delegating budget when this data is cached by a snapshot. */
function prepareCandidateFormatData(input: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  const state = ownData(input), sheets: Record<string, DeepReadonly<Worksheet>> = Object.create(null);
  const formulaEntries: Immutable<RuleFormulaBindingEntry>[] = [];
  const pivotReaders = new Map<string, Map<string, ReturnType<typeof createPivotRuleFormulaReader>>>();
  for (const [id, sheet] of Object.entries(state.document.sheets)) {
    const rules = sheet.conditionalFormats ?? [];
    budget.charge("maxMaterializedCells", 1 + rules.length);
    for (const rule of rules) {
      budget.charge("maxMaterializedCells", rule.ranges.length);
      if (rule.pivotFormulas) {
        if (!rule.scope || rule.formulaBindings) throw new TypeError("Invalid Pivot formula rule ownership.");
        const pivot = state.document.pivotTables[rule.scope.pivotTableId];
        if (!pivot || pivot.sheetId !== id) throw new TypeError("Missing Pivot formula report owner.");
        const result = state.calculation.pivots[pivot.id];
        const reader = createPivotRuleFormulaReader({scope: rule.scope, condition: rule.condition, formulas: rule.pivotFormulas,
          report: {id: pivot.id, sheetId: id, sheetName: sheet.name, anchor: pivot.anchor,
            measureIds: (result?.definition ?? pivot.definition).measures.map(measure => measure.id), cells: result?.layout.cells ?? []},
          grid: {rows: sheet.gridRows, cols: sheet.gridCols}}, budget, registry);
        let rules = pivotReaders.get(id);
        if (!rules) {rules = new Map(); pivotReaders.set(id, rules);}
        if (rules.has(rule.id)) throw new TypeError("Duplicate Pivot formula rule identity.");
        rules.set(rule.id, reader);
      }
      for (const slot of rule.formulaBindings ?? []) {
        budget.charge("maxMaterializedCells", 1);
        formulaEntries.push({...slot, sheetId: id, ruleId: rule.id});
      }
    }
    // Formula evaluation needs sheet identity/visibility, not a mutable copy of
    // cell storage or unrelated document fields. Cell reads use the port below.
    sheets[id] = {id, name: sheet.name, gridRows: sheet.gridRows, gridCols: sheet.gridCols,
      cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
      hiddenRows: sheet.hiddenRows, rowGroups: sheet.rowGroups,
      filteredRows: readSheetFilteredRows(state.document, id),
      conditionalFormats: prepareConditionalFormatRules(detachData<ConditionalFormatRule[]>(rules).map(rule => ({...rule,
        formulaAnchor: rule.formulaAnchor ?? (rule.ranges[0] && normalizeBounds(rule.ranges[0]).topLeft),
        ranges: rule.ranges.flatMap(range => {
          const clipped = projectRuleRangeToGrid(range, {rows: sheet.gridRows, cols: sheet.gridCols});
          return clipped ? [clipped] : [];
        }),
      })), {functionRegistry: registry})};
  }
  const formulaBindings = createRuleFormulaBindingReader(formulaEntries, budget, registry);
  const tables = Object.values(state.document.tables);
  for (const table of tables) budget.charge("maxMaterializedCells", 1 + table.columns.length);
  const capturedTables = detachData<Record<string, SpreadsheetTable>>(state.document.tables);
  return {state, sheets, formulaEntries, pivotReaders, formulaBindings, tables, capturedTables};
}
type PreparedFormatData = ReturnType<typeof prepareCandidateFormatData>;
type CandidateFormatReader = ReturnType<typeof createCandidateFormatReader>;

/** Internal root read composition over one owned candidate. This reader is not
 * installed on a mutable kernel. Root finalization lends features only a scoped
 * read callback and recreates this reader for every settled candidate. */
export function createCandidateFormatReader(input: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  outerBudget: CalculationBudget, limits: CalculationLimits = DEFAULT_CALCULATION_LIMITS,
  /** Set when every read is its own computation with its own limits (the colour filter): a statistic built by one read
   * then charges the same again when a later read reuses it, so whether a read fits never depends on which read came
   * first. Reads of one region share one computation, and one statistic build, instead. */
  separateComputations = false) {
  return createFormatReader(budget => prepareCandidateFormatData(input, registry, budget), registry, outerBudget, limits, separateComputations);
}

/** Snapshot-local lazy preparation. Formula readers capture the delegate, never
 * a previous computation's budget. Failed construction leaves nothing cached. */
export function createSnapshotFormatReader(input: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits) {
  let target: CalculationBudget | undefined;
  let constructionCharges: Map<CumulativeCalculationLimit, number> | undefined;
  const delegate: CalculationBudget = {
    remaining: limit => {
      if (!target) throw new Error("Format reader has no active computation.");
      return target.remaining(limit);
    },
    charge(limit, amount) {
      if (!target) throw new Error("Format reader has no active computation.");
      target.charge(limit, amount);
      if (constructionCharges) constructionCharges.set(limit, (constructionCharges.get(limit) ?? 0) + amount);
    },
  };
  let built: {data: PreparedFormatData; charges: Map<CumulativeCalculationLimit, number>} | undefined;
  return <T>(outerBudget: CalculationBudget, read: (reader: CandidateFormatReader) => T): T => {
    const previous = target;
    try {
      const reader = createFormatReader(budget => {
        target = budget;
        if (built) {
          for (const [limit, amount] of built.charges) budget.charge(limit, amount);
          return built.data;
        }
        const charges = new Map<CumulativeCalculationLimit, number>();
        constructionCharges = charges;
        try {
          const data = prepareCandidateFormatData(input, registry, delegate);
          built = {data, charges};
          return data;
        } finally {constructionCharges = undefined;}
      }, registry, outerBudget, limits);
      return read(reader);
    } finally {target = previous;}
  };
}

function createFormatReader(prepare: (budget: CalculationBudget) => PreparedFormatData, registry: FormulaFunctionRegistryReadView,
  outerBudget: CalculationBudget, limits: CalculationLimits, separateComputations = false) {
  // Totals of what was charged, so that a conditional-format statistic can be charged again where it is reused.
  const totals = new Map<CumulativeCalculationLimit, number>();
  const budget: CalculationBudget = {remaining: limit => outerBudget.remaining(limit), charge(limit, amount) {
    outerBudget.charge(limit, amount);
    totals.set(limit, (totals.get(limit) ?? 0) + amount);
  }};
  const recordCharges = () => {
    const before = new Map(totals);
    return () => {
      const spent = [...totals].map(([limit, total]): [CumulativeCalculationLimit, number] => [limit, total - (before.get(limit) ?? 0)]).filter(([, amount]) => amount > 0);
      return () => { for (const [limit, amount] of spent) budget.charge(limit, amount); };
    };
  };
  const {state, sheets, formulaEntries, pivotReaders, formulaBindings, tables, capturedTables} = prepare(budget);
  const resolveFormula: NonNullable<ConditionalFormatEvaluationOptions["resolveFormula"]> = owner => {
    const pivot = pivotReaders.get(owner.sheetId)?.get(owner.ruleId);
    return pivot ? owner.evaluation === "ruleThreshold" ? pivot.resolveThreshold(owner.formula) : pivot.resolve(owner.formula, owner.cell)
      : formulaBindings.resolve(owner);
  };
  const nameFormulas = createNameFormulaReader(budget, registry);
  const getCellData = (id: string, row: number, col: number): CellData | undefined => {
    if (!Object.hasOwn(state.document.sheets, id)) throw new Error("Conditional read references a missing candidate sheet.");
    const sheet = state.document.sheets[id];
    if (![row, col].every(value => Number.isSafeInteger(value) && value >= 0) || row >= sheet.gridRows || col >= sheet.gridCols) {
      budget.charge("maxCellReads", 1);
      return {input: "", value: new SpreadsheetError(ErrorType.REF)};
    }
    return readCandidateDomainCell({cells: sheet.cells, calculated: state.calculation.cells[id] ?? null,
      generated: state.calculation.generated[id]}, row, col, budget);
  };
  const settings = state.document.settings;
  const maxArrayCells = limits.maxArrayCells;
  let allocationFailure: CalculationLimitError | undefined;
  const resolveTableReference = (reference: DeepReadonly<StructuredReferenceNode>, owner: {readonly sheetId: string; readonly cell: CellCoord}) => {
    budget.charge("maxDependencyEdges", 1 + tables.length);
    const resolved = resolveStructuredReferenceBounds(detachData<StructuredReferenceNode>(reference),
      {tables: capturedTables, currentSheetId: owner.sheetId, currentCell: owner.cell});
    return resolved instanceof SpreadsheetError ? resolved : {sheetId: resolved.sheetId,
      range: {start: resolved.bounds.topLeft, end: resolved.bounds.bottomRight}};
  };
  function reserveArray(height: number, width: number) {
    if (allocationFailure) throw allocationFailure;
    if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1
      || height > maxArrayCells / width) {
      allocationFailure = new CalculationLimitError("maxArrayCells");
      throw allocationFailure;
    }
    budget.charge("maxMaterializedCells", height * width);
  }
  const options = {conversion: resolveValueConversion(settings, readEnvironmentNumeric(registry)), sheets, sheetOrder: state.document.sheetOrder, namedRanges: state.document.namedRanges,
    getCellData, resolveNameFormula: nameFormulas.resolve, resolveFormula: formulaEntries.length || pivotReaders.size ? resolveFormula : undefined, resolveTableReference, cache: createConditionalFormatEvaluationCache(), ...(separateComputations ? {recordCharges} : {}), functionRegistry: registry,
    reserveFormulaRange: reserveArray,
    isSheetFilterMode(sheetId: string) {
      budget.charge("maxCellReads", 1);
      return readSheetFilterMode(state.document, sheetId);
    },
    // A range that could never be read cell by cell (A:A) stops below its last row with content.
    rangeExtent(sheetId: string, top: number, left: number, bottom: number, right: number) {
      const width = right - left + 1;
      if (!(bottom - top + 1 > maxArrayCells / width || bottom - top + 1 > limits.maxCellReads / width)) return bottom;
      const last = lastCandidateRow({cells: state.document.sheets[sheetId].cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, top, left, bottom, right, budget);
      budget.charge("maxMaterializedCells", (bottom - last) * width);
      return last;
    },
    resources: {step: () => budget.charge("maxExpressionSteps", 1), reserveArray},
    reserveStatistics(ranges: readonly DeepReadonly<CellRange>[]) {
      if (allocationFailure) throw allocationFailure;
      let cells = 0;
      for (const range of ranges) {
        const {topLeft, bottomRight} = normalizeBounds(range);
        const height = bottomRight.row - topLeft.row + 1, width = bottomRight.col - topLeft.col + 1;
        // Sum declared coverage before traversal. Overlapping ranges reserve
        // conservatively; the evaluator still deduplicates their cell values.
        if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1
          || height > (maxArrayCells - cells) / width) {
          allocationFailure = new CalculationLimitError("maxArrayCells");
          throw allocationFailure;
        }
        cells += height * width;
      }
      budget.charge("maxMaterializedCells", cells);
    },
    clock: state.evaluation,
    createRandomSource: (owner: {sheetId: string; cell: Readonly<CellCoord>; ruleId: string; expression: string}) =>
      createEvaluationRandom(state.evaluation.randomSeed, ["conditionalFormat", owner.sheetId, owner.cell.row, owner.cell.col, owner.ruleId, owner.expression]),
    ...(settings.workbookName === null ? {} : {workbookName: settings.workbookName})};
  function authoredBase(sheetId: string, coord: Immutable<CellCoord>, cell: ReturnType<typeof readCandidateCell>) {
    const grid = state.document.sheets[sheetId];
    if (grid.rowFormats !== undefined || grid.columnFormats !== undefined) budget.charge("maxCellReads", 1);
    return readEffectiveAuthoredFormat(grid, coord.row, coord.col, cell);
  }
  function authoredFormat(sheetId: string, coord: Immutable<CellCoord>) {
    const grid = state.document.sheets[sheetId];
    const cell = readCandidateCell({cells: grid.cells, calculated: state.calculation.cells[sheetId] ?? null,
      generated: state.calculation.generated[sheetId]}, coord.row, coord.col, budget);
    return ownData(authoredBase(sheetId, coord, cell));
  }
  return Object.freeze({
    authoredFormat,
    read(sheetId: string, coord: Immutable<CellCoord>) {
      if (allocationFailure) throw allocationFailure;
      const sheet = Object.hasOwn(sheets, sheetId) ? sheets[sheetId] : undefined;
      if (!sheet) throw new TypeError("The format worksheet does not exist.");
      const grid = state.document.sheets[sheetId];
      if (![coord.row, coord.col].every(value => Number.isSafeInteger(value) && value >= 0)
        || coord.row >= grid.gridRows || coord.col >= grid.gridCols) throw new TypeError("The format coordinate is outside its worksheet.");
      const cell = readCandidateCell({cells: grid.cells, calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId]}, coord.row, coord.col, budget);
      budget.charge("maxDependencyEdges", sheet.conditionalFormats?.length ?? 0);
      const conditional = getConditionalFormatPatch(sheet, coord, options);
      budget.charge("maxCellReads", tables.length);
      const table = getSpreadsheetTableCellStyle(tables.filter(item => item.sheetId === sheetId), coord);
      const baseFormat = authoredBase(sheetId, coord, cell);
      const composed = resolveSpreadsheetTableCellFormat(baseFormat, table, conditional);
      const rawText = composed.format?.textColor, defaultText = state.document.defaultTextColor;
      const hyperlink = !!cell?.hyperlink || cell?.formulaHyperlinkTarget !== undefined;
      // Preserve old absent-default semantics; new hyperlink defaults are fixed blue.
      const textColorAutomatic = defaultText === undefined ? rawText === undefined
        : rawText === undefined ? !hyperlink : colorSpecsEqual(rawText, defaultText);
      return ownData({...composed, textColorAutomatic, ...(composed.format?.textColor === undefined ? {textColorSource: "default" as const} : {}), format: resolveCellFormat(composed.format, state.document.colorTheme, state.document.defaultTextColor === undefined ? undefined : cell?.hyperlink || cell?.formulaHyperlinkTarget !== undefined ? DEFAULT_CELL_HYPERLINK_TEXT_COLOR : state.document.defaultTextColor)});
    },
  });
}
