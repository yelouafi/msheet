import {normalizeBounds} from "@msheet/core/bounds";
import {getRemainingRuleRanges} from "./range-transfer-coverage";
import {isCellCoordinate, MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {prepareTableRangeReferences} from "./table-range-references";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import {decodeNameReferenceRename, rewriteRenamedNameReferences} from "./name-reference-rename";
import type {NameReferenceRename} from "../model/name-reference-rename";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import {moveCellContent} from "./move-cell-content";
import {rewriteMovedFormulaNames} from "./move-formula-name-scope";
import { decodeDocumentGeneratedReferenceRegions } from "./document-generated-reference-regions";
import type { CellCoord, CellRange, SelectionRange } from "@msheet/core/types";
import { renameNamedRangeQualifierRefsInFormula, type FormulaFunctionRegistryReadView, renameTableColumnsRefsInFormula, renameTableRefsInFormula, invalidateTableColumnRefsInFormula, invalidateSheetRefsInFormula, renameSheetRefsInFormula, translateFormulaReferences } from "@msheet/formula-language";
import { AxisSplice } from "../internal/axis-splice";
import {projectWorksheetRuleInterval} from "../internal/structural-range";
import { CellShift } from "../internal/cell-shift";
import { rewriteCellShiftFormulaReferences, validateCellShiftFormulaReferences } from "./cell-shift-formula-references";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { CalculationBudget } from "../model/calculation-limits";
import { partitionStructuralFormulaAxis } from "./structural-formula-partitions";
import { projectStructuralFormulaInstance } from "./structural-formula-instance";

import type { RuleReferenceTransform, StructuralFormulaBinding } from "../model/rule-formula-binding";
export type { StructuralFormulaBinding } from "../model/rule-formula-binding";
type Basis = StructuralFormulaBinding["basis"];

/** Owned binding plans for surviving and interior inserted cells. Keep the transform in the
 * binding rather than translating one rewritten template across clipped ranges.
 * These segments share one logical rule; no rule IDs or populations are created. */
export function prepareStructuralFormulaBindings(basis: Basis, ranges: readonly Immutable<CellRange>[], axis: "row" | "col",
  splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  const coverage: SelectionRange[] = [];
  for (const range of ranges) {
    budget.charge("maxMaterializedCells", 1);
    if (range.sheet !== undefined || ![range.start, range.end].every(point => isCellCoordinate(point.row, point.col))) throw new TypeError("Invalid formula binding coverage.");
    coverage.push({start: {row: Math.min(range.start.row, range.end.row), col: Math.min(range.start.col, range.end.col)},
      end: {row: Math.max(range.start.row, range.end.row), col: Math.max(range.start.col, range.end.col)}});
  }
  const common = ownData({kind: "structural" as const, axis, target: basis.target,
    ...(generatedRegions?.length ? {generatedRegions: decodeDocumentGeneratedReferenceRegions(generatedRegions, axis, splice, budget)} : {}), splice: {kind: splice.kind, size: splice.size, index: splice.index, count: splice.count}});
  const bindings: StructuralFormulaBinding[] = [];
  for (const range of unionRuleRanges(coverage, budget)) {
    const cuts = partitionStructuralFormulaAxis({...basis, start: range.start[axis], end: range.end[axis]}, axis, splice, budget);
    for (let i = 0; i + 1 < cuts.length; i++) {
      budget.charge("maxCellReads", 1);
      const start = cuts[i], end = cuts[i + 1] - 1;
      const destination = basis.host.id === basis.target.id ? splice.mapInterval(start, end) : [start, end];
      if (!destination) continue;
      budget.charge("maxMaterializedCells", 1);
      bindings.push({basis, transforms: [{...common, sourceStart: start, destinationStart: destination[0]}],
        range: {start: {...range.start, [axis]: destination[0]}, end: {...range.end, [axis]: destination[1]}}});
    }
  }
  return inheritInsertedFormulaBindings(bindings, coverage, basis.target, axis, splice, budget);
}

/** Append another edit without recursively nesting programs or enumerating
 * covered cells. Only host displacement boundaries require new segments. */
export function extendStructuralFormulaBindings(current: readonly Immutable<StructuralFormulaBinding>[], target: Basis["target"],
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const generated = generatedRegions?.length ? decodeDocumentGeneratedReferenceRegions(generatedRegions, axis, splice, budget) : undefined;
  const result: StructuralFormulaBinding[] = [];
  for (const binding of current) {
    budget.charge("maxCellReads", 1);
    const start = binding.range.start[axis], end = binding.range.end[axis];
    const hostMoves = binding.basis.host.id === target.id;
    const cuts = [start, end + 1];
    if (hostMoves) for (const cut of [splice.index, ...(splice.kind === "delete" ? [splice.index + splice.count] : [])])
      if (cut > start && cut <= end) cuts.push(cut);
    cuts.sort((a, b) => a - b);
    for (let i = 0; i + 1 < cuts.length; i++) {
      const first = cuts[i], last = cuts[i + 1] - 1;
      const mapped = hostMoves ? splice.mapInterval(first, last) : [first, last];
      if (!mapped) continue;
      budget.charge("maxMaterializedCells", binding.transforms.length + 2);
      result.push({basis: binding.basis, range: {start: {...binding.range.start, [axis]: mapped[0]}, end: {...binding.range.end, [axis]: mapped[1]}},
        transforms: [...binding.transforms, {kind: "structural", axis, target, sourceStart: first, destinationStart: mapped[0],
          ...(generated === undefined ? {} : {generatedRegions: generated}),
          splice: {kind: splice.kind, size: splice.size, index: splice.index, count: splice.count}}]});
    }
  }
  budget.charge("maxMaterializedCells", current.length);
  return inheritInsertedFormulaBindings(result, current.map(binding => binding.range), target, axis, splice, budget);
}

/** Fill inherited gaps: interior insertions, leading whole-axis insertions and
 * pinned deletion tails. Partitions remain part of one logical rule. */
export function inheritInsertedFormulaBindings(projected: readonly StructuralFormulaBinding[], coverage: readonly Immutable<SelectionRange>[],
  target: Basis["target"], axis: "row" | "col", splice: Pick<AxisSplice, "kind" | "index" | "count" | "size">, budget: CalculationBudget, includeVacatedTail = false) {
  if (!projected.some(binding => { budget.charge("maxCellReads", 1); return binding.basis.host.id === target.id; })) return ownData(projected);
  const other = axis === "row" ? "col" : "row";
  // Pin the union once per logical rule, never individual historical partitions.
  // Subtract surviving programs to find exactly the uncovered inserted/edge bands.
  const worksheetSize = axis === "row" ? MAX_ROWS : MAX_COLS;
  let bands: readonly Immutable<SelectionRange>[];
  if (splice.size === worksheetSize) {
    const projection = new AxisSplice(splice.kind, splice.size, splice.index, splice.count);
    const logical = unionRuleRanges(coverage, budget);
    bands = logical.flatMap(range => {
      budget.charge("maxCellReads", 1);
      const mapped = projectWorksheetRuleInterval(range, axis, projection);
      if (!mapped) return [];
      budget.charge("maxMaterializedCells", 1);
      return [{start: {...range.start, [axis]: mapped[0]}, end: {...range.end, [axis]: mapped[1]}}];
    });
    // Adjacent logical areas can share an insertion cross-section without
    // coalescing into one rectangle; preserve that existing inheritance too.
    if (splice.kind === "insert") bands = unionRuleRanges([...bands,
      ...insertedRuleCoverage(logical, axis, splice, budget, includeVacatedTail)], budget);
    for (const binding of projected) {
      budget.charge("maxCellReads", 1);
      bands = getRemainingRuleRanges(bands, {rows: MAX_ROWS, cols: MAX_COLS}, normalizeBounds(binding.range), budget);
    }
  } else bands = insertedRuleCoverage(coverage, axis, splice, budget, includeVacatedTail);
  const inherited: Immutable<StructuralFormulaBinding>[] = [];
  for (const range of bands) {
    budget.charge("maxCellReads", 1);
    const sourceIndex = splice.kind === "delete" ? range.start[axis] - 1
      : splice.index === 0 ? splice.count : splice.index - 1;
    const donors: {binding: StructuralFormulaBinding; start: number; end: number}[] = [];
    for (const binding of projected) {
      budget.charge("maxCellReads", 1);
      if (binding.basis.host.id !== target.id || binding.range.start[axis] > sourceIndex || binding.range.end[axis] < sourceIndex) continue;
      const start = Math.max(range.start[other], binding.range.start[other]);
      const end = Math.min(range.end[other], binding.range.end[other]);
      if (start > end) continue;
      budget.charge("maxMaterializedCells", 1);
      donors.push({binding, start, end});
    }
    donors.sort((a, b) => { budget.charge("maxDependencyEdges", 1); return a.start - b.start; });
    let cursor = range.start[other];
    for (const donor of donors) {
      if (donor.start !== cursor) throw new TypeError("Inconsistent inserted formula donor coverage.");
      inherited.push(copyStructuralFormulaBinding(donor.binding,
        {start: {...range.start, [other]: donor.start},
          end: {...range.end, [other]: donor.end}}, axis, sourceIndex, budget));
      cursor = donor.end + 1;
    }
    if (cursor !== range.end[other] + 1) throw new TypeError("Incomplete inserted formula donor coverage.");
  }
  budget.charge("maxMaterializedCells", projected.length + inherited.length);
  return ownData([...projected, ...inherited]);
}

/** Interior insertion coverage is shared by formula and nonformula rules. */
export function insertedRuleCoverage(coverage: readonly Immutable<SelectionRange>[], axis: "row" | "col",
  splice: Pick<AxisSplice, "kind" | "index" | "count" | "size">, budget: CalculationBudget, includeVacatedTail = false) {
  // Finite cell-shift insertion retains its existing interior inheritance.
  // Worksheet-sized owners also fill gaps introduced by the shared pins.
  const worksheetSize = axis === "row" ? MAX_ROWS : MAX_COLS;
  if (splice.kind === "delete") {
    if (splice.size !== worksheetSize) return [];
    const projection = new AxisSplice(splice.kind, splice.size, splice.index, splice.count);
    return unionRuleRanges(coverage.flatMap(range => {
      budget.charge("maxCellReads", 1);
      const mapped = projectWorksheetRuleInterval(range, axis, projection);
      // The shared interval projection is the authority for sheet-edge pins.
      const surviving = projection.mapReferenceInterval(range.start[axis], range.end[axis]);
      return mapped && surviving && mapped[1] > surviving[1]
        ? [{start: {...range.start, [axis]: surviving[1] + 1}, end: {...range.end, [axis]: mapped[1]}}] : [];
    }), budget);
  }
  if (!includeVacatedTail && splice.index >= splice.size - splice.count) return [];
  const other = axis === "row" ? "col" : "row";
  // Intersect the two cross-sections of logical coverage. Arbitrary formula
  // partition boundaries must not change whether a cell inherits the rule.
  const sections = [splice.index - 1, splice.index].map(index => {
    const ranges: SelectionRange[] = [];
    for (const range of coverage) {
      budget.charge("maxCellReads", 1);
      const mapped = splice.size === worksheetSize
        ? projectWorksheetRuleInterval(range, axis, new AxisSplice(splice.kind, splice.size, splice.index, splice.count)) : undefined;
      const leadingPin = index === -1 && mapped?.[0] === 0;
      if (!leadingPin && (range.start[axis] > index || range.end[axis] < index)) continue;
      budget.charge("maxMaterializedCells", 1);
      ranges.push({start: {...range.start, [axis]: splice.index}, end: {...range.end, [axis]: splice.index + splice.count - 1}});
    }
    return unionRuleRanges(ranges, budget);
  });
  const bands: SelectionRange[] = [];
  for (const before of sections[0]) for (const after of sections[1]) {
    budget.charge("maxDependencyEdges", 1);
    const start = Math.max(before.start[other], after.start[other]), end = Math.min(before.end[other], after.end[other]);
    if (start > end) continue;
    budget.charge("maxMaterializedCells", 1);
    bands.push({start: {...before.start, [other]: start}, end: {...before.end, [other]: end}});
  }
  return bands;
}

/** Inherit formulas from one neighboring row/column after structural projection.
 * Each destination copies the resolved donor formula; it does not move that donor
 * or extrapolate the original template through a deleted/clipped reference. */
export function copyStructuralFormulaBinding(binding: Immutable<StructuralFormulaBinding>, range: Immutable<SelectionRange>,
  axis: "row" | "col", sourceIndex: number, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const other = axis === "row" ? "col" : "row";
  if ((![range.start, range.end].every(point => isCellCoordinate(point.row, point.col))
    || !Number.isInteger(sourceIndex) || sourceIndex < 0 || sourceIndex >= (axis === "row" ? MAX_ROWS : MAX_COLS))
    || range.start.row > range.end.row || range.start.col > range.end.col
    || sourceIndex < binding.range.start[axis] || sourceIndex > binding.range.end[axis]
    || range.start[other] < binding.range.start[other] || range.end[other] > binding.range.end[other])
    throw new TypeError("Invalid formula binding donor coverage.");
  budget.charge("maxMaterializedCells", binding.transforms.length + 2);
  return ownData<StructuralFormulaBinding>({basis: binding.basis, range,
    transforms: [...binding.transforms, {kind: "copy", axis, sourceIndex}]});
}

/** Preserve rename ordering relative to structural edits and donor copies. */
export function renameStructuralFormulaBindings(current: readonly Immutable<StructuralFormulaBinding>[],
  sheetId: string, oldName: string, newName: string, budget: CalculationBudget) {
  if (![sheetId, oldName, newName].every(value => typeof value === "string" && value.trim())) throw new TypeError("Invalid formula binding rename.");
  budget.charge("maxExpressionSteps", sheetId.length + oldName.length + newName.length);
  const result: StructuralFormulaBinding[] = [];
  for (const binding of current) {
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    result.push({...binding, transforms: [...binding.transforms, {kind: "renameSheet", sheetId, oldName, newName}]});
  }
  return ownData(result);
}

/** Retire bindings owned by the deleted sheet; surviving programs retain an
 * ordered invalidation so later name reuse cannot reconnect old references. */
export function deleteStructuralFormulaBindingSheet(current: readonly Immutable<StructuralFormulaBinding>[],
  sheetId: string, sheetName: string, budget: CalculationBudget, tableNames: readonly string[] = []) {
  if (![sheetId, sheetName].every(value => typeof value === "string" && value.trim())) throw new TypeError("Invalid formula binding sheet deletion.");
  budget.charge("maxExpressionSteps", sheetId.length + sheetName.length);
  budget.charge("maxMaterializedCells", tableNames.length);
  for (const name of tableNames) {
    if (typeof name !== "string" || !name.trim()) throw new TypeError("Invalid deleted formula table name.");
    budget.charge("maxExpressionSteps", name.length);
  }
  const result: StructuralFormulaBinding[] = [];
  for (const binding of current) {
    budget.charge("maxCellReads", 1);
    if (binding.basis.host.id === sheetId) continue;
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    result.push({...binding, transforms: [...binding.transforms, {kind: "deleteSheet", sheetId, sheetName, ...(tableNames.length ? {tableNames} : {})}]});
  }
  return ownData(result);
}

export function renameStructuralFormulaBindingTable(current: readonly Immutable<StructuralFormulaBinding>[],
  oldName: string, newName: string, budget: CalculationBudget) {
  if (![oldName, newName].every(name => typeof name === "string" && name.trim())) throw new TypeError("Invalid formula binding table rename.");
  budget.charge("maxExpressionSteps", oldName.length + newName.length);
  const result: StructuralFormulaBinding[] = [];
  for (const binding of current) {
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    result.push({...binding, transforms: [...binding.transforms, {kind: "renameTable", oldName, newName}]});
  }
  return ownData(result);
}

export function transformStructuralFormulaBindingTables(current: readonly Immutable<StructuralFormulaBinding>[],
  transform: Extract<RuleReferenceTransform, {kind: "renameTableColumns" | "invalidateTableColumns"}>, budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", transform.tables.length);
  for (const table of transform.tables) {
    budget.charge("maxMaterializedCells", "renames" in table ? table.renames.length : table.columnNames.length);
    budget.charge("maxExpressionSteps", table.sheetId.length + table.tableName.length);
    if ("renames" in table) for (const rename of table.renames) budget.charge("maxExpressionSteps", rename.oldColumnName.length + rename.newColumnName.length);
    else for (const name of table.columnNames) budget.charge("maxExpressionSteps", name.length);
  }
  if (transform.kind === "invalidateTableColumns") for (const region of transform.implicitRanges ?? []) {
    budget.charge("maxMaterializedCells", region.columnNames.length + 1);
    budget.charge("maxExpressionSteps", region.sheetId.length);
    for (const name of region.columnNames) budget.charge("maxExpressionSteps", name.length);
  }
  const owned = ownData(transform), result: StructuralFormulaBinding[] = [];
  for (const binding of current) {
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    result.push({...binding, transforms: [...binding.transforms, owned]});
  }
  return ownData(result);
}

export function renameStructuralFormulaBindingWorkbook(current: readonly Immutable<StructuralFormulaBinding>[],
  oldName: string, newName: string, budget: CalculationBudget, nameKeys?: readonly string[]) {
  if (![oldName, newName].every(name => typeof name === "string" && name.trim())) throw new TypeError("Invalid formula binding workbook rename.");
  budget.charge("maxExpressionSteps", oldName.length + newName.length);
  const result: StructuralFormulaBinding[] = [];
  for (const binding of current) {
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    result.push({...binding, transforms: [...binding.transforms, {kind: "renameWorkbook", oldName, newName, ...(nameKeys === undefined ? {} : {nameKeys})}]});
  }
  return ownData(result);
}

/** Resolve a binding at a destination cell; no calculation or state authority. */
export function readStructuralFormulaBinding(binding: Immutable<StructuralFormulaBinding>, cell: Immutable<CellCoord>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  return resolveStructuralFormulaBindingState(binding, cell, budget, registry).formula;
}

/** Replay once for formula consumers and canonical rebasing, including current hosts. */
export function resolveStructuralFormulaBindingState(binding: Immutable<StructuralFormulaBinding>, cell: Immutable<CellCoord>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const {range} = binding;
  if (![cell.row, cell.col].every(Number.isSafeInteger) || cell.row < range.start.row || cell.row > range.end.row
    || cell.col < range.start.col || cell.col > range.end.col) throw new TypeError("Cell outside formula binding coverage.");
  let point = {...cell};
  let cellHost = binding.basis.host;
  const copyDestinations = new Map<number, number>();
  for (let i = binding.transforms.length - 1; i >= 0; i--) {
    budget.charge("maxDependencyEdges", 1);
    const step = binding.transforms[i];
    if (step.kind === "move") {
      if (step.relocate) {
        if (cellHost.id !== step.nameScope.targetSheetId) throw new TypeError("Inconsistent formula move host transition.");
        point = {row: point.row + step.sourceRange.start.row - step.targetStart.row,
          col: point.col + step.sourceRange.start.col - step.targetStart.col};
        if (point.row < step.sourceRange.start.row || point.row > step.sourceRange.end.row
          || point.col < step.sourceRange.start.col || point.col > step.sourceRange.end.col)
          throw new TypeError("Formula move instance is outside the captured source range.");
        cellHost = {id: step.nameScope.sourceSheetId, name: step.nameScope.sourceSheetName};
      }
      continue;
    }
    if (step.kind === "rehost") {
      if (cellHost.id !== step.target.id) throw new TypeError("Inconsistent formula binding host transition.");
      cellHost = step.source; continue;
    }
    if (step.kind === "convertTableToRange" || step.kind === "renameName" || step.kind === "renameSheet" || step.kind === "deleteSheet" || step.kind === "renameTable" || step.kind === "renameTableColumns" || step.kind === "invalidateTableColumns" || step.kind === "renameWorkbook") continue;
    if (step.kind === "copy") {
      budget.charge("maxMaterializedCells", 1);
      copyDestinations.set(i, point[step.axis]);
      point = {...point, [step.axis]: step.sourceIndex};
    } else point = {...point, [step.axis]: step.sourceStart + (point[step.axis] - step.destinationStart)};
  }
  for (const coord of [point, binding.basis.anchor]) if (!isCellCoordinate(coord.row, coord.col))
    throw new TypeError("Invalid formula binding basis coordinate.");
  budget.charge("maxExpressionSteps", binding.basis.formula.length);
  let formula = translateFormulaReferences(binding.basis.formula, point.row - binding.basis.anchor.row, point.col - binding.basis.anchor.col);
  let host = binding.basis.referenceHost ?? cellHost;
  for (let i = 0; i < binding.transforms.length; i++) {
    const step = binding.transforms[i];
    budget.charge("maxDependencyEdges", 1);
    if (step.kind === "move") {
      const scope = step.nameScope;
      if (step.relocate && cellHost.id !== scope.sourceSheetId) throw new TypeError("Inconsistent formula move host transition.");
      const moved = moveCellContent({kind: "formula", formula}, {sourceSheetName: scope.sourceSheetName,
        targetSheetName: scope.targetSheetName, sourceStart: step.sourceRange.start, sourceEnd: step.sourceRange.end,
        targetStart: step.targetStart, referenceHostSheetName: host.name,
        outputHostSheetName: step.relocate && !step.preserveReferenceHost ? scope.targetSheetName : host.name}, budget);
      if (moved.kind !== "formula") throw new TypeError("Formula move lost its formula content.");
      formula = moved.formula;
      if (step.relocate) {
        if (!step.preserveReferenceHost && (scope.sourceLocalNames.length || scope.unresolvedSourceNames.length || scope.shadowedWorkbookNames.length)) {
          if (!registry) throw new TypeError("Formula move name replay requires a function registry.");
          formula = rewriteMovedFormulaNames(formula, scope, budget, registry);
        }
        point = {row: point.row + step.targetStart.row - step.sourceRange.start.row,
          col: point.col + step.targetStart.col - step.sourceRange.start.col};
        cellHost = {id: scope.targetSheetId, name: scope.targetSheetName};
        if (!step.preserveReferenceHost) host = cellHost;
      }
      continue;
    }
    if (step.kind === "rehost") {
      if (cellHost.id !== step.source.id) throw new TypeError("Inconsistent formula binding host transition.");
      cellHost = step.target; host = step.target; continue;
    }
    if (step.kind === "renameName") {
      if (!registry) throw new TypeError("Defined-name rename replay requires a function registry.");
      formula = rewriteRenamedNameReferences(formula, host.id, step, budget, registry);
      continue;
    }
    if (step.kind === "renameWorkbook") {
      budget.charge("maxExpressionSteps", formula.length + step.oldName.length + step.newName.length);
      if (step.nameKeys) budget.charge("maxMaterializedCells", step.nameKeys.length);
      const names = step.nameKeys === undefined ? undefined : new Set(step.nameKeys);
      formula = renameNamedRangeQualifierRefsInFormula(formula, step.oldName, step.newName, {decimalSeparator: ".", functionRegistry: registry,
        shouldRename: reference => names === undefined || names.has(reference.name.toUpperCase())});
      continue;
    }
    if (step.kind === "convertTableToRange") {
      const {table} = step, {start, end} = table.range;
      budget.charge("maxExpressionSteps", formula.length);
      formula = prepareTableRangeReferences(formula, table, step.sheetName, {sheetId: host.id, cell: point,
        includeImplicit: host.id === table.sheetId && point.row >= start.row && point.row <= end.row && point.col >= start.col && point.col <= end.col}, budget);
      continue;
    }
    if (step.kind === "invalidateTableColumns") {
      for (const table of step.tables) {
        budget.charge("maxExpressionSteps", formula.length + table.tableName.length);
        budget.charge("maxDependencyEdges", table.columnNames.length);
        const {start, end} = table.range;
        formula = invalidateTableColumnRefsInFormula(formula, {tableName: table.tableName, columnNames: table.columnNames,
          invalidateEntireTable: table.entireTable,
          includeImplicit: host.id === table.sheetId && point.row >= start.row && point.row <= end.row && point.col >= start.col && point.col <= end.col});
      }
      for (const region of step.implicitRanges ?? []) {
        budget.charge("maxCellReads", 1);
        const {start, end} = region.range;
        if (host.id !== region.sheetId || point.row < start.row || point.row > end.row || point.col < start.col || point.col > end.col) continue;
        budget.charge("maxExpressionSteps", formula.length);
        budget.charge("maxDependencyEdges", region.columnNames.length);
        // No explicit reference can name an empty table: only implicit column
        // occurrences in the captured historical owner region are invalidated.
        formula = invalidateTableColumnRefsInFormula(formula, {tableName: "", columnNames: region.columnNames, includeImplicit: true});
      }
      continue;
    }
    if (step.kind === "renameTableColumns") {
      for (const table of step.tables) {
        budget.charge("maxExpressionSteps", formula.length + table.tableName.length);
        budget.charge("maxDependencyEdges", table.renames.length);
        const {start, end} = table.range;
        formula = renameTableColumnsRefsInFormula(formula, {tableName: table.tableName, renames: table.renames,
          includeImplicit: host.id === table.sheetId && point.row >= start.row && point.row <= end.row && point.col >= start.col && point.col <= end.col});
      }
      continue;
    }
    if (step.kind === "renameTable") {
      budget.charge("maxExpressionSteps", formula.length + step.oldName.length + step.newName.length);
      formula = renameTableRefsInFormula(formula, step.oldName, step.newName);
      continue;
    }
    if (step.kind === "deleteSheet") {
      if (host.id === step.sheetId || binding.basis.host.id === step.sheetId) throw new TypeError("Formula binding retained a deleted host.");
      budget.charge("maxExpressionSteps", formula.length + step.sheetName.length);
      formula = invalidateSheetRefsInFormula(formula, step.sheetName, {decimalSeparator: "."});
      for (const tableName of step.tableNames ?? []) {
        budget.charge("maxExpressionSteps", formula.length + tableName.length);
        formula = invalidateTableColumnRefsInFormula(formula, {tableName, columnNames: [], invalidateEntireTable: true});
      }
      continue;
    }
    if (step.kind === "renameSheet") {
      budget.charge("maxExpressionSteps", formula.length + step.oldName.length + step.newName.length);
      formula = renameSheetRefsInFormula(formula, step.oldName, step.newName, {decimalSeparator: "."});
      if (host.id === step.sheetId) host = {...host, name: step.newName};
      if (cellHost.id === step.sheetId) cellHost = {...cellHost, name: step.newName};
      continue;
    }
    if (step.kind === "copy") {
      const destination = copyDestinations.get(i)!;
      budget.charge("maxExpressionSteps", formula.length);
      formula = translateFormulaReferences(formula, step.axis === "row" ? destination - point.row : 0,
        step.axis === "col" ? destination - point.col : 0);
      point = {...point, [step.axis]: destination};
      continue;
    }
    if (step.kind === "translate") {
      const offset = step.destinationStart - step.sourceStart;
      budget.charge("maxExpressionSteps", formula.length);
      formula = translateFormulaReferences(formula, step.axis === "row" ? offset : 0, step.axis === "col" ? offset : 0);
      point = {...point, [step.axis]: point[step.axis] + offset};
      continue;
    }
    const splice = step.splice;
    if (step.retainNameDonor) {
      const projection = new AxisSplice(splice.kind, splice.size, splice.index, splice.count);
      formula = step.generatedRegions ? rewriteStructuralGeneratedFormulaReferences(formula, host.name, step.target.name, step.generatedRegions, step.axis, projection, budget)
        : rewriteStructuralFormulaReferences(formula, host.name, step.target.name, step.axis, projection, budget);
      continue;
    }
    if (step.lane) {
      const shift = new CellShift(splice.kind, step.axis, splice.size, splice.index, splice.count, step.lane.start, step.lane.end);
      const destination = step.relocate !== false && cellHost.id === step.target.id ? shift.mapCoordinate(point) : point;
      if (!destination) throw new TypeError("Deleted formula binding instance.");
      if (step.relocate === false && shift.kind === "delete") validateCellShiftFormulaReferences(formula, host.name, step.target.name, shift, budget);
      formula = rewriteCellShiftFormulaReferences(formula, host.name, step.target.name, shift, budget);
      point = {...destination};
      continue;
    }
    const projected = projectStructuralFormulaInstance({...binding.basis, host, cellSheetId: cellHost.id, formula, anchor: point, cell: point, target: step.target, generatedRegions: step.generatedRegions}, step.axis,
      new AxisSplice(splice.kind, splice.size, splice.index, splice.count), budget);
    if (!projected) throw new TypeError("Deleted formula binding instance.");
    point = {...projected.cell}; formula = projected.formula;
  }
  if (point.row !== cell.row || point.col !== cell.col) throw new TypeError("Inconsistent formula binding displacement.");
  return {formula, host, cellHost};
}

export function renameStructuralFormulaBindingName(current: readonly Immutable<StructuralFormulaBinding>[],
  input: Immutable<NameReferenceRename>, budget: CalculationBudget) {
  const transform = decodeNameReferenceRename(input, budget);
  return ownData(current.map(binding => {
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    return {...binding, transforms: [...binding.transforms, transform]};
  }));
}
