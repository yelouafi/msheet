import {validationFormulaBasis} from "./validation-formula-basis";
import {createBorderEdgeKey, parseBorderEdgeKey} from "@msheet/core/borders";
import type {RectBounds} from "@msheet/core/bounds";
import type {AxisFormatRun, BorderEdge, CellRange} from "@msheet/core/types";
import type {ColorSpec, ColorTheme} from "@msheet/core/colors";
import {CellEditor, readStoredCell, storedCells, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell, AuthoredSheet, CalculatedCell} from "../model/workbook";
import type {GeneratedSheet} from "../model/generated-sheet";
import type {StoredValue} from "../model/value";
import type {CapturedRangeCopySource} from "../range-copy-source";
import {axisFormatsEqual} from "@msheet/core/axis-formats";
import {captureRangeValues} from "./capture-range-values";
import {prepareCopyRangeSource} from "./copy-range-source";
import {literal} from "./literal-cell-content";
import {captureRangeRules} from "./capture-range-rules";
import {unionRuleRanges} from "../internal/row-range-permutation";
import {anchoredValidationCondition, resolveCopyRuleFormulaBindings} from "./resolve-copy-rule-formula-bindings";
import {packedRuleRangePieces, preparePackedRuleFormulaPermutation} from "./packed-rule-formula-permutation";

type Run = {readonly start: number; readonly end: number};
/** Sorted interval lookup: grid height never determines capture work. */
function runMap(runs: readonly Run[], budget: CalculationBudget) {
  let size = 0;
  const offsets = runs.map(run => {
    budget.charge("maxMaterializedCells", 1);
    const offset = size; size += run.end - run.start + 1; return offset;
  });
  const find = (index: number) => {
    let low = 0, high = runs.length;
    while (low < high) {
      budget.charge("maxExpressionSteps", 1);
      const mid = (low + high) >>> 1;
      if (runs[mid].end < index) low = mid + 1; else high = mid;
    }
    return low;
  };
  return {runs, size, find, at(index: number) {
    const i = find(index), run = runs[i];
    return run && index >= run.start ? offsets[i] + index - run.start : undefined;
  }};
}

/** A finite synthetic rectangle anchored at the original selection's top-left.
 * All stores are visited once; coordinates use binary searches over visible runs.
 * Formula/spill values use ordinary generated-cell copy's exact typed literals. */
export function packVisibleCopySource(source: {
  readonly sheet: Immutable<AuthoredSheet>;
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
  readonly defaultTextColor?: ColorSpec;
  readonly colorTheme?: Immutable<ColorTheme>;
}, bounds: Immutable<RectBounds>,
  blocks: readonly Immutable<CellRange>[], budget: CalculationBudget): CapturedRangeCopySource {
  const original = source.sheet;
  const collect = (axis: "row" | "col") => {
    const runs = new Map<number, Run>();
    for (const block of blocks) {
      budget.charge("maxExpressionSteps", 1);
      if (!runs.has(block.start[axis])) {
        budget.charge("maxMaterializedCells", 1); runs.set(block.start[axis], {start: block.start[axis], end: block.end[axis]});
      }
    }
    return [...runs.values()]; // readVisibleRanges publishes row-major sorted blocks.
  };
  const rows = collect("row"), cols = collect("col"), rowMap = runMap(rows, budget), colMap = runMap(cols, budget);
  const from = bounds.topLeft;
  const range = {start: from, end: {row: from.row + rowMap.size - 1, col: from.col + colMap.size - 1}};
  const input = {...original, rows: original.gridRows, cols: original.gridCols, calculated: source.calculated, generated: source.generated};
  const materialized = prepareCopyRangeSource(input, bounds, budget), capturedValues = captureRangeValues(input, bounds, budget);
  const cells = new CellEditor<AuthoredCell>(null, new PackedCellCodec<AuthoredCell>()), values = new CellEditor<StoredValue>(null);
  const coordinate = (row: number, col: number) => {
    const r = rowMap.at(row), c = colMap.at(col);
    return r === undefined || c === undefined ? undefined : {row: from.row + r, col: from.col + c};
  };
  const rowAxis = {...rowMap, origin: from.row}, colAxis = {...colMap, origin: from.col};
  const image = (ranges: readonly Immutable<CellRange>[]) => unionRuleRanges(
    [...packedRuleRangePieces(ranges, rowAxis, colAxis, budget)].map(piece => piece.range), budget);
  const packedAnchor = (anchor: {readonly row: number; readonly col: number} | undefined, ranges: readonly Immutable<CellRange>[]) =>
    anchor && coordinate(anchor.row, anchor.col) || ranges[0].start;
  const capturedRules = captureRangeRules(original, bounds, budget);
  const dataValidationRules = capturedRules.dataValidationRules.flatMap(rule => {
    const ranges = image(rule.ranges);
    if (!ranges.length) return [];
    const {anchor, slots} = resolveCopyRuleFormulaBindings({family: "validation", rule}, original, budget);
    const condition = anchoredValidationCondition(rule), basis = validationFormulaBasis(condition);
    const formulaBindings = slots && preparePackedRuleFormulaPermutation(slots, rowAxis, colAxis, budget);
    budget.charge("maxMaterializedCells", 1);
    return [{...rule, ranges, condition: anchor && basis.anchored
      ? basis.rebuild(undefined, packedAnchor(anchor, ranges)) : condition, ...(formulaBindings ? {formulaBindings} : {})}];
  });
  const conditionalFormats = capturedRules.conditionalFormats.flatMap(rule => {
    const ranges = image(rule.ranges);
    if (!ranges.length) return [];
    const {anchor, slots} = resolveCopyRuleFormulaBindings({family: "conditionalFormat", rule}, original, budget);
    const formulaBindings = slots && preparePackedRuleFormulaPermutation(slots, rowAxis, colAxis, budget);
    budget.charge("maxMaterializedCells", 1);
    return [{...rule, ranges, ...(anchor ? {formulaAnchor: packedAnchor(anchor, ranges)} : {}), ...(formulaBindings ? {formulaBindings} : {})}];
  });
  const install = (row: number, col: number, cell: Immutable<AuthoredCell> | undefined, value: Immutable<StoredValue>) => {
    const to = coordinate(row, col); if (!to) return;
    const base = cell ?? {content: {kind: "formula" as const, formula: "="}};
    const {note: _note, commentThread: _thread, ...metadata} = base;
    const formulaValue = base.content.kind === "formula" || base.content.value === null && value !== null;
    const content = formulaValue ? literal(value) : base.content;
    budget.charge("maxMaterializedCells", 1); cells.set(to.row, to.col, ownData({...metadata, content}));
  };
  for (const [row, col, cell] of storedCellsInRange(materialized, from.row, from.col, bounds.bottomRight.row, bounds.bottomRight.col,
    () => budget.charge("maxCellReads", 1))) {
    budget.charge("maxCellReads", 1);
    const stored = readStoredCell(capturedValues, row, col);
    install(row, col, cell, stored.present ? stored.value : null);
  }
  for (const [row, col, value] of storedCells(capturedValues)) {
    budget.charge("maxCellReads", 2);
    const to = coordinate(row, col); if (!to) continue;
    budget.charge("maxMaterializedCells", 1); values.set(to.row, to.col, value);
    if (!readStoredCell(materialized, row, col).present) install(row, col, undefined, value);
  }
  const formats = (source: readonly Immutable<AxisFormatRun>[] | undefined, runs: readonly Run[], map: ReturnType<typeof runMap>) => {
    const result: Immutable<AxisFormatRun>[] = [];
    for (const run of source ?? []) {
      budget.charge("maxCellReads", 1);
      for (let i = map.find(run.start); i < runs.length && runs[i].start <= run.end; i++) {
        budget.charge("maxMaterializedCells", 1);
        const next = {...run, start: map.at(Math.max(run.start, runs[i].start))!, end: map.at(Math.min(run.end, runs[i].end))!};
        const previous = result[result.length - 1];
        if (previous && previous.end + 1 === next.start && axisFormatsEqual(previous.format, next.format))
          result[result.length - 1] = {...previous, end: next.end};
        else result.push(next);
      }
    }
    return result.length ? result : undefined;
  };
  const rowFormats = formats(original.rowFormats, rows, rowMap), columnFormats = formats(original.columnFormats, cols, colMap);
  const columnWidths: Record<number, number> = {};
  for (const [key, width] of Object.entries(original.columnWidths ?? {})) {
    budget.charge("maxCellReads", 1);
    const col = colMap.at(Number(key));
    if (col !== undefined) {budget.charge("maxMaterializedCells", 1); columnWidths[from.col + col] = width;}
  }
  const borderEdges: Record<string, Immutable<BorderEdge>> = {};
  for (const [key, edge] of Object.entries(original.borderEdges)) {
    budget.charge("maxCellReads", 1);
    const parsed = parseBorderEdgeKey(key)!;
    for (const owner of ["start", "end"] as const) {
      if (!edge[owner]) continue;
      const row = parsed.axis === "horizontal" ? parsed.line - (owner === "start" ? 1 : 0) : parsed.offset;
      const col = parsed.axis === "vertical" ? parsed.line - (owner === "start" ? 1 : 0) : parsed.offset;
      const to = coordinate(row, col); if (!to) continue;
      const targetKey = parsed.axis === "horizontal" ? createBorderEdgeKey(parsed.axis, to.row + (owner === "start" ? 1 : 0), to.col)
        : createBorderEdgeKey(parsed.axis, to.col + (owner === "start" ? 1 : 0), to.row);
      budget.charge("maxMaterializedCells", 1);
      borderEdges[targetKey] = {...borderEdges[targetKey], [owner]: edge[owner]};
    }
  }
  return ownData({range, visibleSource: {rows, cols}, values: values.finish().cells,
    ...(rowFormats || columnFormats ? {axisFormats: {...(rowFormats ? {rowFormats} : {}), ...(columnFormats ? {columnFormats} : {})}} : {}),
    colorContext: {defaultTextColor: source.defaultTextColor ?? "#000000", ...(source.colorTheme ? {colorTheme: source.colorTheme} : {})},
    sheet: {id: original.id, name: original.name, gridRows: original.gridRows, gridCols: original.gridCols,
      cells: cells.finish().cells, merges: {}, borderEdges, columnWidths, dataValidationRules, conditionalFormats}});
}
