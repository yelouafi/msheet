import {assertLaminarOutline} from "./features/document-outline";
import type {CapturedAxisOutlines} from "./features/whole-axis-outlines";
import {axisSpans} from "./features/whole-axis-ranges";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {decodeDocumentAxisFormats} from "./features/document-axis-formats";
import type {CapturedAxisFormats} from "./features/captured-axis-formats";
import {normalizeColorSpec, normalizeColorTheme} from "@msheet/core/colors";
import {planDocumentCellRecords} from "./features/document-cell-records";
import {decodeDocumentValue} from "./model/document-value";
import {decodeDocumentAxisMap} from "./features/document-sheet-geometry";
import type {StoredValue} from "./model/value";
import type {AuthoredCell} from "./model/workbook";
import type {CellRange} from "@msheet/core/types";
import {getOwnerCellForBorderEdge, parseBorderEdgeKey} from "@msheet/core/borders";
import {ownData, type Immutable} from "./internal/owned-data";
import {storedCells, readStoredCell} from "./internal/cell-store";
import {readDocumentRecord} from "./model/document-record";
import {isValidWorksheetName} from "./model/sheet-name";
import {createCalculationBudget, resolveCalculationLimits, type CalculationLimits, type CalculationBudget} from "./model/calculation-limits";
import {planDocumentAuthoredCells} from "./features/document-authored-cells";
import {decodeDocumentBorders} from "./features/document-borders";
import {decodeDocumentDataValidation} from "./features/document-data-validation";
import {decodeDocumentConditionalFormats} from "./features/document-conditional-formats";
import {readRangeCopySource, registerRangeCopySource, type CapturedRangeCopySource, type WorkbookRangeCopySource} from "./range-copy-source";
import type {WorkbookDocumentCell} from "./workbook-document";
import {reanchorExportedRangeRules} from "./features/reanchor-exported-range-rules";

/** Format-neutral selected data. Adapters own serialization and envelope versions.
 * Import always produces a detached copy; this data grants no source-move authority. */
export interface WorkbookRangeDocument {
  readonly axis?: WorkbookRangeCopySource["axis"];
  readonly axisFormats?: CapturedAxisFormats;
  readonly axisOutlines?: CapturedAxisOutlines;
  readonly colorContext?: CapturedRangeCopySource["colorContext"];
  readonly range: Immutable<CellRange>;
  readonly values?: readonly {readonly row: number; readonly col: number; readonly data: Immutable<StoredValue>}[];
  readonly sheet: Omit<CapturedRangeCopySource["sheet"], "cells" | "merges"> & {readonly cells: readonly WorkbookDocumentCell[]};
}
export interface WorkbookRangeDocumentExportOptions {
  /** Preserve historical programs by default. Single-expression consumers can
   * request equivalent formulas anchored at each rule's first covered cell;
   * histories that cannot be represented this way reject rather than flatten. */
  readonly ruleFormulaAnchors?: "preserve" | "first-covered-cell";
}

export function exportWorkbookRangeDocument(source: WorkbookRangeCopySource, limits: Partial<CalculationLimits> = {},
  options: WorkbookRangeDocumentExportOptions = {}): Immutable<WorkbookRangeDocument> {
  const captured = readRangeCopySource(source), budget = createCalculationBudget(resolveCalculationLimits(limits));
  const configuration = readDocumentRecord(options, ["ruleFormulaAnchors"]);
  if (configuration.ruleFormulaAnchors !== undefined && configuration.ruleFormulaAnchors !== "preserve" && configuration.ruleFormulaAnchors !== "first-covered-cell")
    throw new TypeError("Invalid range-document rule anchor policy.");
  const {cells: store, merges: _merges, ...sheet} = captured.sheet;
  const cells: WorkbookDocumentCell[] = [];
  for (const [row, col, data] of storedCells<AuthoredCell>(store)) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1); cells.push({row, col, data});
  }
  const values: {row: number; col: number; data: Immutable<StoredValue>}[] | undefined = captured.values === undefined ? undefined : [];
  if (values) for (const [row, col, data] of storedCells<StoredValue>(captured.values!)) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1); values.push({row, col, data});
  }
  budget.charge("maxMaterializedCells", captured.colorContext?.formulaHyperlinkCells?.length ?? 0);
  return ownData({...(captured.axis ? {axis: captured.axis} : {}), ...(captured.axisFormats ? {axisFormats: captured.axisFormats} : {}), ...(captured.axisOutlines ? {axisOutlines: captured.axisOutlines} : {}), ...(captured.colorContext ? {colorContext: captured.colorContext} : {}), range: captured.range, sheet: {...sheet, cells,
    ...(configuration.ruleFormulaAnchors === "first-covered-cell" ? reanchorExportedRangeRules(captured.sheet, budget) : {})},
    ...(values === undefined ? {} : {values})});
}

/** Decode without publishing a workbook or evaluating formulas. Range paste still
 * applies destination protection, ownership, validation and calculation limits. */
export function importWorkbookRangeDocument(input: unknown, limits: Partial<CalculationLimits> = {}): WorkbookRangeCopySource {
  return decodeRangeDocument(input, createCalculationBudget(resolveCalculationLimits(limits)));
}

const RANGE_DOCUMENT_KEYS = ["range", "sheet", "values", "colorContext", "axisFormats", "axisOutlines", "axis"] as const;

function* planRangeDocument(input: unknown, budget: CalculationBudget): Generator<void, WorkbookRangeCopySource, unknown> {
  const root = readDocumentRecord(input, RANGE_DOCUMENT_KEYS);
  const context = root.colorContext === undefined ? undefined : readDocumentRecord(root.colorContext, ["defaultTextColor", "colorTheme", "formulaHyperlinkCells"]);
  let colorContext: CapturedRangeCopySource["colorContext"] = context === undefined ? undefined : {defaultTextColor: normalizeColorSpec(context.defaultTextColor),
    ...(context.colorTheme === undefined ? {} : {colorTheme: normalizeColorTheme(context.colorTheme)})};
  const sheet = readDocumentRecord(root.sheet, ["id", "name", "gridRows", "gridCols", "cells", "borderEdges", "dataValidationRules", "conditionalFormats", "columnWidths", "rowHeights", "hiddenRows", "hiddenColumns"]);
  if (typeof sheet.id !== "string" || !sheet.id.length || !isValidWorksheetName(sheet.name)) throw new TypeError("Invalid range document sheet identity.");
  if (![sheet.gridRows, sheet.gridCols].every(value => typeof value === "number" && Number.isSafeInteger(value) && value > 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid range document grid.");
  const grid = {rows: sheet.gridRows as number, cols: sheet.gridCols as number};
  const rawRange = readDocumentRecord(root.range, ["start", "end"]);
  const coord = (input: unknown) => {
    const value = readDocumentRecord(input, ["row", "col"]);
    if (typeof value.row !== "number" || typeof value.col !== "number" || ![value.row, value.col].every(n => Number.isSafeInteger(n) && n >= 0)
      || value.row >= grid.rows || value.col >= grid.cols) throw new TypeError("Invalid range document coordinate.");
    return {row: value.row, col: value.col};
  };
  const range = {start: coord(rawRange.start), end: coord(rawRange.end)};
  if (range.start.row > range.end.row || range.start.col > range.end.col) throw new TypeError("Range document coordinates must be normalized.");
  const axis = root.axis;
  if (axis !== undefined && axis !== "columns" && axis !== "rows" && axis !== "sheet") throw new TypeError("Invalid range document axis.");
  const spans = axisSpans(axis);
  if (spans.rows && (range.start.row !== 0 || range.end.row !== grid.rows - 1)
    || spans.cols && (range.start.col !== 0 || range.end.col !== grid.cols - 1))
    throw new TypeError("Range document axis must span its source grid.");
  const axes = root.axisFormats === undefined ? undefined : readDocumentRecord(root.axisFormats, ["rowFormats", "columnFormats"]);
  const axisFormats = axes === undefined ? undefined : {
    ...(axes.rowFormats === undefined ? {} : {rowFormats: decodeDocumentAxisFormats(axes.rowFormats, "row", spans.rows ? MAX_ROWS : range.end.row - range.start.row + 1, budget)}),
    ...(axes.columnFormats === undefined ? {} : {columnFormats: decodeDocumentAxisFormats(axes.columnFormats, "column", spans.cols ? MAX_COLS : range.end.col - range.start.col + 1, budget)}),
  };
  if (axisFormats && !Object.keys(axisFormats).length) throw new TypeError("Range document axis context must not be empty.");
  const outlines = root.axisOutlines === undefined ? undefined : readDocumentRecord(root.axisOutlines, ["rows", "columns"]);
  const decodeCapturedOutlines = (family: "rows" | "columns") => {
    const input = outlines?.[family];
    if (input === undefined) return undefined;
    if (axis !== "sheet" && axis !== family) throw new TypeError("Range document outlines require matching axis intent.");
    if (!Array.isArray(input)) throw new TypeError("Invalid range document outline collection.");
    budget.charge("maxMaterializedCells", input.length);
    const first = family === "rows" ? range.start.row : range.start.col, last = family === "rows" ? range.end.row : range.end.col;
    const groups: {start: number; end: number; collapsed: boolean}[] = [];
    for (let index = 0; index < input.length; index++) {
      budget.charge("maxDependencyEdges", 1);
      const entry = Object.getOwnPropertyDescriptor(input, String(index));
      if (!entry || !("value" in entry)) throw new TypeError("Range document outlines require plain entries.");
      const group = readDocumentRecord(entry.value, ["start", "end", "collapsed"]);
      if (typeof group.start !== "number" || typeof group.end !== "number"
        || !Number.isSafeInteger(group.start) || !Number.isSafeInteger(group.end)
        || group.start < first || group.start > group.end || group.end > last || typeof group.collapsed !== "boolean")
        throw new TypeError("Invalid range document outline group.");
      groups.push({start: group.start, end: group.end, collapsed: group.collapsed});
    }
    return assertLaminarOutline(groups, budget);
  };
  if (outlines && (!axis || outlines.rows === undefined && outlines.columns === undefined))
    throw new TypeError("Range document outlines require a nonempty axis context.");
  const outlineRows = decodeCapturedOutlines("rows"), outlineColumns = decodeCapturedOutlines("columns");
  const axisOutlines = outlines === undefined ? undefined : ownData({...(outlineRows === undefined ? {} : {rows: outlineRows}),
    ...(outlineColumns === undefined ? {} : {columns: outlineColumns})});
  const contains = (cell: {readonly row: number; readonly col: number}) => cell.row >= range.start.row && cell.row <= range.end.row
    && cell.col >= range.start.col && cell.col <= range.end.col;
  const cells = yield* planDocumentAuthoredCells(sheet.cells, grid, budget);
  for (const [row, col] of storedCells<AuthoredCell>(cells)) {
    budget.charge("maxCellReads", 1);
    if (!contains({row, col})) throw new TypeError("Range document contains an outside cell.");
  }
  if (context?.formulaHyperlinkCells !== undefined) {
    if (!Array.isArray(context.formulaHyperlinkCells)) throw new TypeError("Invalid formula hyperlink capture metadata.");
    budget.charge("maxMaterializedCells", context.formulaHyperlinkCells.length);
    const seen = new Set<string>(), positions: {row: number; col: number}[] = [];
    for (const item of context.formulaHyperlinkCells) {
      budget.charge("maxCellReads", 1);
      const position = coord(item), key = `${position.row}:${position.col}`;
      const cell = readStoredCell<AuthoredCell>(cells, position.row, position.col);
      if (!contains(position) || seen.has(key) || !cell.present || cell.value.content.kind !== "formula")
        throw new TypeError("Invalid formula hyperlink capture position.");
      seen.add(key); positions.push(position);
      yield;
    }
    colorContext = {...colorContext!, formulaHyperlinkCells: positions};
  }
  const values = root.values === undefined ? undefined : yield* planDocumentCellRecords<StoredValue>(root.values, grid, decodeDocumentValue, budget);
  if (values !== undefined) for (const [row, col] of storedCells<StoredValue>(values)) {
    budget.charge("maxCellReads", 1);
    if (!contains({row, col})) throw new TypeError("Range document contains an outside captured value.");
  }
  const columnWidths = sheet.columnWidths === undefined ? undefined : decodeDocumentAxisMap(sheet.columnWidths, grid.cols, "dimension", budget);
  if (columnWidths) for (const column of Object.keys(columnWidths)) {
    budget.charge("maxCellReads", 1);
    if (Number(column) < range.start.col || Number(column) > range.end.col) throw new TypeError("Range document contains an outside column width.");
  }
  const borderEdges = decodeDocumentBorders(sheet.borderEdges, grid, budget).edges;
  for (const [key, edge] of Object.entries(borderEdges)) for (const side of ["start", "end"] as const) {
    budget.charge("maxCellReads", 1);
    if (edge[side] && !contains(getOwnerCellForBorderEdge(parseBorderEdgeKey(key)!, side)!)) throw new TypeError("Range document contains an outside border owner.");
  }
  const dataValidationRules = decodeDocumentDataValidation(sheet.dataValidationRules === undefined ? [] : sheet.dataValidationRules, grid, budget, sheet.id, true);
  const conditionalFormats = decodeDocumentConditionalFormats(sheet.conditionalFormats === undefined ? [] : sheet.conditionalFormats, grid, budget, sheet.id, sheet.name, true);
  const ids = new Set<string>();
  for (const rule of [...dataValidationRules, ...conditionalFormats]) {
    budget.charge("maxCellReads", 1);
    if (ids.has(rule.id)) throw new TypeError("Range document rule identities must be unique.");
    ids.add(rule.id);
    if ("scope" in rule && rule.scope) throw new TypeError("Range document cannot own a Pivot-scoped rule.");
    for (const area of rule.ranges) {
      budget.charge("maxCellReads", 1);
      // Axis captures retain worksheet-space rule coverage on the captured
      // whole axis, just as axis-format runs do. Other dimensions stay finite.
      const containsRule = (cell: {readonly row: number; readonly col: number}) =>
        cell.row >= range.start.row && cell.row <= (spans.rows ? MAX_ROWS - 1 : range.end.row)
        && cell.col >= range.start.col && cell.col <= (spans.cols ? MAX_COLS - 1 : range.end.col);
      if (!containsRule(area.start) || !containsRule(area.end)) throw new TypeError("Range document contains outside rule coverage.");
    }
  }
  const decodeAxisMetadata = (field: "rowHeights" | "hiddenRows" | "hiddenColumns") => {
    const input = sheet[field];
    if (input === undefined) return undefined;
    const vertical = field !== "hiddenColumns";
    if (axis !== "sheet" && axis !== (vertical ? "rows" : "columns")) throw new TypeError("Range document axis metadata requires matching axis intent.");
    const map = field === "rowHeights" ? decodeDocumentAxisMap(input, grid.rows, "dimension", budget)
      : decodeDocumentAxisMap(input, vertical ? grid.rows : grid.cols, "visibility", budget);
    for (const key of Object.keys(map)) {
      budget.charge("maxCellReads", 1);
      const index = Number(key), first = vertical ? range.start.row : range.start.col, last = vertical ? range.end.row : range.end.col;
      if (index < first || index > last) throw new TypeError("Range document contains outside axis metadata.");
    }
    return map;
  };
  const rowHeights = decodeAxisMetadata("rowHeights") as Readonly<Record<number, number>> | undefined;
  const hiddenRows = decodeAxisMetadata("hiddenRows") as Readonly<Record<number, boolean>> | undefined;
  const hiddenColumns = decodeAxisMetadata("hiddenColumns") as Readonly<Record<number, boolean>> | undefined;
  return registerRangeCopySource(ownData({...(axis ? {axis} : {}), ...(axisFormats ? {axisFormats} : {}), ...(axisOutlines ? {axisOutlines} : {}), ...(colorContext ? {colorContext} : {}), range, ...(values === undefined ? {} : {values}), sheet: {id: sheet.id, name: sheet.name, gridRows: grid.rows, gridCols: grid.cols,
    cells, merges: {}, borderEdges, dataValidationRules, conditionalFormats, ...(columnWidths === undefined ? {} : {columnWidths}), ...(rowHeights === undefined ? {} : {rowHeights}),
    ...(hiddenRows === undefined ? {} : {hiddenRows}), ...(hiddenColumns === undefined ? {} : {hiddenColumns})}}));
}

function decodeRangeDocument(input: unknown, budget: CalculationBudget): WorkbookRangeCopySource {
  const plan = planRangeDocument(input, budget);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** Detached incremental import. Each step decodes at most maxWork cell records
 * or advances a store assembly checkpoint. Only finish exposes a paste source. */
export function createWorkbookRangeDocumentImportTask(input: unknown, limits: Partial<CalculationLimits> = {}) {
  const resolved = resolveCalculationLimits(limits);
  // Bound the largest retained arrays before copying caller-owned input. The
  // decoder still accounts for every record and derived allocation independently.
  const root = readDocumentRecord(input, RANGE_DOCUMENT_KEYS);
  const sheet = readDocumentRecord(root.sheet, ["id", "name", "gridRows", "gridCols", "cells", "borderEdges", "dataValidationRules", "conditionalFormats", "columnWidths", "rowHeights", "hiddenRows", "hiddenColumns"]);
  const captureBudget = createCalculationBudget(resolved);
  const axes = root.axisFormats === undefined ? undefined : readDocumentRecord(root.axisFormats, ["rowFormats", "columnFormats"]);
  for (const runs of [axes?.rowFormats, axes?.columnFormats]) if (Array.isArray(runs)) captureBudget.charge("maxMaterializedCells", runs.length);
  const outlines = root.axisOutlines === undefined ? undefined : readDocumentRecord(root.axisOutlines, ["rows", "columns"]);
  for (const groups of [outlines?.rows, outlines?.columns]) if (Array.isArray(groups)) captureBudget.charge("maxMaterializedCells", groups.length);
  const context = root.colorContext === undefined ? undefined : readDocumentRecord(root.colorContext, ["defaultTextColor", "colorTheme", "formulaHyperlinkCells"]);
  for (const records of [sheet.cells, root.values, context?.formulaHyperlinkCells]) if (Array.isArray(records)) captureBudget.charge("maxMaterializedCells", records.length);
  const budget = createCalculationBudget(resolved);
  const plan = planRangeDocument(ownData(input), budget);
  let step = plan.next();
  let failure: unknown;
  let failed = false;
  const advance = () => {
    if (failed) throw failure;
    try {step = plan.next();} catch (error) {failed = true; failure = error; throw error;}
  };
  return Object.freeze({
    prepareNext(maxWork: number): boolean {
      if (!Number.isSafeInteger(maxWork) || maxWork <= 0) throw new TypeError("Import work must be a positive safe integer.");
      if (failed) throw failure;
      for (let count = 0; count < maxWork && !step.done; count++) advance();
      return step.done === true;
    },
    finish(): WorkbookRangeCopySource {
      if (failed) throw failure;
      while (!step.done) advance();
      return step.value;
    },
  });
}

/** Multi-area clipboard import shares one work budget across every region. */
export function importWorkbookRangeDocuments(input: unknown, limits: Partial<CalculationLimits> = {}): readonly WorkbookRangeCopySource[] {
  if (!Array.isArray(input) || !input.length || input.length > 1024) throw new TypeError("Range documents require one to 1024 regions.");
  const budget = createCalculationBudget(resolveCalculationLimits(limits));
  budget.charge("maxMaterializedCells", input.length);
  const result: WorkbookRangeCopySource[] = [];
  for (let index = 0; index < input.length; index++) {
    const entry = Object.getOwnPropertyDescriptor(input, String(index));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid range document entry.");
    const source = decodeRangeDocument(entry.value, budget);
    if (result.length) {
      const first = readRangeCopySource(result[0]).sheet, next = readRangeCopySource(source).sheet;
      if (first.id !== next.id || first.name !== next.name || first.gridRows !== next.gridRows || first.gridCols !== next.gridCols)
        throw new TypeError("Range documents must share one source worksheet.");
    }
    result.push(source);
  }
  return Object.freeze(result);
}
