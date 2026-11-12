import {isCellCoordinate} from "@msheet/core/cell-address";
import {decodeTableRangeConversion} from "./table-range-conversion-binding";
import {decodeNameReferenceRename} from "./name-reference-rename";
import { decodeDocumentGeneratedReferenceRegions } from "./document-generated-reference-regions";
import {decodeDocumentFormulaMove} from "./document-formula-move";
import type { SelectionRange } from "@msheet/core/types";
import { unionRuleRanges } from "../internal/row-range-permutation";
import { AxisSplice } from "../internal/axis-splice";
import { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import type { StructuralFormulaBinding } from "./structural-formula-bindings";

function dataList(input: unknown, budget: CalculationBudget): unknown[] {
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Invalid formula transform list.");
  budget.charge("maxMaterializedCells", input.length);
  const result: unknown[] = [];
  for (let i = 0; i < input.length; i++) {
    const field = Object.getOwnPropertyDescriptor(input, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid formula transform list entry.");
    result.push(field.value);
  }
  return result;
}
function label(input: unknown, budget: CalculationBudget): string {
  if (typeof input !== "string" || !input.trim()) throw new TypeError("Invalid formula transform name.");
  budget.charge("maxExpressionSteps", input.length);
  return input;
}

function index(input: unknown): number {
  if (typeof input !== "number" || !Number.isSafeInteger(input) || input < 0 || input >= Number.MAX_SAFE_INTEGER)
    throw new TypeError("Invalid formula binding coordinate.");
  return input;
}
function point(input: unknown) {
  const value = record(input, ["row", "col"]);
  const point = {row: index(value.row), col: index(value.col)};
  if (!isCellCoordinate(point.row, point.col)) throw new TypeError("Invalid formula coordinate.");
  return point;
}
function sheet(input: unknown, budget: CalculationBudget) {
  const value = record(input, ["id", "name"]);
  if (typeof value.id !== "string" || !value.id.trim() || typeof value.name !== "string" || !value.name.trim())
    throw new TypeError("Invalid formula binding sheet.");
  budget.charge("maxExpressionSteps", value.id.length + value.name.length);
  return {id: value.id, name: value.name};
}

/** Decode a historical formula program, proving affine structural displacement
 * over its entire rectangle. Historical anchors need not fit today's grid.
 * Rule composition separately owns complete, nonoverlapping formula coverage. */
export function decodeDocumentFormulaBinding(input: unknown, hostId: string,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, allowDeferred = false) {
  if (![grid.rows, grid.cols].every(n => Number.isSafeInteger(n) && n > 0)) throw new TypeError("Invalid formula binding grid.");
  const value = record(input, ["range", "basis", "transforms"]);
  const rawRange = record(value.range, ["start", "end"]), range = {start: point(rawRange.start), end: point(rawRange.end)};
  if (range.start.row > range.end.row || range.start.col > range.end.col || range.end.row >= grid.rows || range.end.col >= grid.cols)
    throw new TypeError("Invalid formula binding coverage.");
  const rawBasis = record(value.basis, ["formula", "anchor", "host", "target", "referenceHost"]);
  if (typeof rawBasis.formula !== "string" || !rawBasis.formula.startsWith("=") || rawBasis.formula.length < 2)
    throw new TypeError("Invalid formula binding formula.");
  budget.charge("maxExpressionSteps", rawBasis.formula.length);
  const basis = {formula: rawBasis.formula, anchor: point(rawBasis.anchor), host: sheet(rawBasis.host, budget), target: sheet(rawBasis.target, budget),
    ...(rawBasis.referenceHost === undefined ? {} : {referenceHost: sheet(rawBasis.referenceHost, budget)})};
  if (basis.host.id !== hostId) throw new TypeError("Formula binding host mismatch.");
  const rawSteps = value.transforms;
  if (!Array.isArray(rawSteps) || Object.getPrototypeOf(rawSteps) !== Array.prototype) throw new TypeError("Invalid formula binding transforms.");
  budget.charge("maxMaterializedCells", rawSteps.length + 1);
  const transforms: StructuralFormulaBinding["transforms"][number][] = [];
  for (let i = 0; i < rawSteps.length; i++) {
    const field = Object.getOwnPropertyDescriptor(rawSteps, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid formula binding transform entry.");
    const step = record(field.value, ["kind", "table", "axis", "sourceIndex", "sourceStart", "destinationStart", "splice", "target", "sheetId", "oldName", "newName", "sheetName", "tableNames", "tables", "implicitRanges", "generatedRegions", "source", "sourceRange", "targetStart", "relocate", "nameScope", "preserveReferenceHost", "lane", "scope", "workbookName", "sheets", "destination", "nameKeys", "retainNameDonor", "deferred"]);
    if (step.kind === "convertTableToRange") {transforms.push(decodeTableRangeConversion(step, budget)); continue;}
    if (step.kind === "move") {transforms.push(decodeDocumentFormulaMove(step, budget)); continue;}
    if (step.kind === "rehost") {
      record(step, ["kind", "source", "target"]);
      const source = sheet(step.source, budget), target = sheet(step.target, budget);
      if (source.id === target.id && source.name === target.name) throw new TypeError("Invalid formula binding host transition.");
      transforms.push({kind: "rehost", source, target}); continue;
    }
    if (step.kind === "invalidateTableColumns") {
      record(step, ["kind", "tables", "implicitRanges"]);
      const tables = dataList(step.tables, budget).map(input => {
        const table = record(input, ["sheetId", "tableName", "range", "columnNames", "entireTable"]), rawRange = record(table.range, ["start", "end"]);
        const range = {start: point(rawRange.start), end: point(rawRange.end)};
        if (range.start.row > range.end.row || range.start.col > range.end.col || typeof table.entireTable !== "boolean") throw new TypeError("Invalid historical table removal.");
        return {sheetId: label(table.sheetId, budget), tableName: label(table.tableName, budget), range,
          columnNames: dataList(table.columnNames, budget).map(name => label(name, budget)), entireTable: table.entireTable};
      });
      const implicitRanges = step.implicitRanges === undefined ? undefined : dataList(step.implicitRanges, budget).map(input => {
        const region = record(input, ["sheetId", "range", "columnNames"]), rawRange = record(region.range, ["start", "end"]);
        const range = {start: point(rawRange.start), end: point(rawRange.end)};
        if (range.start.row > range.end.row || range.start.col > range.end.col) throw new TypeError("Invalid historical implicit-reference region.");
        return {sheetId: label(region.sheetId, budget), range, columnNames: dataList(region.columnNames, budget).map(name => label(name, budget))};
      });
      transforms.push({kind: "invalidateTableColumns", tables, ...(implicitRanges === undefined ? {} : {implicitRanges})});
      continue;
    }
    if (step.kind === "renameTableColumns") {
      record(step, ["kind", "tables"]);
      const tables = dataList(step.tables, budget).map(input => {
        const table = record(input, ["sheetId", "tableName", "range", "renames"]), rawRange = record(table.range, ["start", "end"]);
        const range = {start: point(rawRange.start), end: point(rawRange.end)};
        if (range.start.row > range.end.row || range.start.col > range.end.col) throw new TypeError("Invalid historical table range.");
        const seen = new Set<string>();
        const renames = dataList(table.renames, budget).map(input => {
          const rename = record(input, ["oldColumnName", "newColumnName"]);
          const oldColumnName = label(rename.oldColumnName, budget), newColumnName = label(rename.newColumnName, budget);
          if (seen.has(oldColumnName.toUpperCase())) throw new TypeError("Duplicate formula column rename.");
          seen.add(oldColumnName.toUpperCase());
          return {oldColumnName, newColumnName};
        });
        return {sheetId: label(table.sheetId, budget), tableName: label(table.tableName, budget), range, renames};
      });
      transforms.push({kind: "renameTableColumns", tables});
      continue;
    }
    if (step.kind === "deleteSheet") {
      record(step, ["kind", "sheetId", "sheetName", "tableNames"]);
      const removed = sheet({id: step.sheetId, name: step.sheetName}, budget);
      if (removed.id === hostId) throw new TypeError("Formula binding retained a deleted host.");
      const tableNames: string[] = [];
      if (step.tableNames !== undefined) {
        if (!Array.isArray(step.tableNames)) throw new TypeError("Invalid deleted formula tables.");
        budget.charge("maxMaterializedCells", step.tableNames.length);
        for (let j = 0; j < step.tableNames.length; j++) {
          const field = Object.getOwnPropertyDescriptor(step.tableNames, String(j));
          if (!field || !("value" in field) || typeof field.value !== "string" || !field.value.trim()) throw new TypeError("Invalid deleted formula table.");
          budget.charge("maxExpressionSteps", field.value.length);
          tableNames.push(field.value);
        }
      }
      transforms.push({kind: "deleteSheet", sheetId: removed.id, sheetName: removed.name,
        ...(step.tableNames === undefined ? {} : {tableNames})});
      continue;
    }
    if (step.kind === "renameName") {
      transforms.push(decodeNameReferenceRename(step, budget));
      continue;
    }
    if (step.kind === "renameTable" || step.kind === "renameWorkbook") {
      record(step, step.kind === "renameWorkbook" ? ["kind", "oldName", "newName", "nameKeys"] : ["kind", "oldName", "newName"]);
      if (typeof step.oldName !== "string" || !step.oldName.trim() || typeof step.newName !== "string" || !step.newName.trim()) throw new TypeError("Invalid formula table rename.");
      budget.charge("maxExpressionSteps", step.oldName.length + step.newName.length);
      const nameKeys = step.kind === "renameWorkbook" && step.nameKeys !== undefined ? dataList(step.nameKeys, budget).map(value => {
        if (typeof value !== "string" || !value || value !== value.trim().toUpperCase()) throw new TypeError("Invalid captured workbook name.");
        budget.charge("maxExpressionSteps", value.length);
        return value;
      }) : undefined;
      transforms.push({kind: step.kind, oldName: step.oldName, newName: step.newName, ...(nameKeys === undefined ? {} : {nameKeys})});
      continue;
    }
    if (step.kind === "renameSheet") {
      record(step, ["kind", "sheetId", "oldName", "newName"]);
      const from = sheet({id: step.sheetId, name: step.oldName}, budget), to = sheet({id: step.sheetId, name: step.newName}, budget);
      transforms.push({kind: "renameSheet", sheetId: from.id, oldName: from.name, newName: to.name});
      continue;
    }
    if (step.axis !== "row" && step.axis !== "col") throw new TypeError("Invalid formula binding axis.");
    if (step.kind === "translate") {
      record(step, ["kind", "axis", "sourceStart", "destinationStart", "deferred"]);
      if (step.deferred !== undefined && (!allowDeferred || step.deferred !== true)) throw new TypeError("Invalid deferred formula translation.");
      transforms.push({kind: "translate", axis: step.axis, sourceStart: index(step.sourceStart), destinationStart: index(step.destinationStart),
        ...(step.deferred ? {deferred: true as const} : {})});
      continue;
    }
    if (step.kind === "copy") {
      record(step, ["kind", "table", "axis", "sourceIndex"]);
      transforms.push({kind: "copy", axis: step.axis, sourceIndex: index(step.sourceIndex)});
    } else {
      record(step, ["kind", "axis", "sourceStart", "destinationStart", "splice", "target", "generatedRegions", "lane", "retainNameDonor", "relocate"]);
      if (step.kind !== "structural") throw new TypeError("Invalid formula binding transform kind.");
      if (step.relocate !== undefined && (step.relocate !== false || step.lane === undefined
        || step.sourceStart !== step.destinationStart || step.retainNameDonor !== undefined || step.generatedRegions !== undefined))
        throw new TypeError("Invalid detached formula reference shift.");
      const raw = record(step.splice, ["kind", "size", "index", "count"]);
      if (raw.kind !== "insert" && raw.kind !== "delete") throw new TypeError("Invalid formula binding splice.");
      if (step.retainNameDonor !== undefined && (step.retainNameDonor !== true || step.lane !== undefined
        || raw.index !== 0 || typeof raw.count !== "number" || typeof raw.size !== "number" || raw.count < raw.size
        || step.sourceStart !== 0 || step.destinationStart !== 0)) throw new TypeError("Invalid retained name donor.");
      if (step.lane !== undefined) {
        if (step.generatedRegions !== undefined) throw new TypeError("Cell shift bindings cannot contain generated-region overrides.");
        const lane = record(step.lane, ["start", "end"]);
        const shift = new CellShift(raw.kind, step.axis, index(raw.size), index(raw.index), index(raw.count), index(lane.start), index(lane.end));
        transforms.push({kind: "structural", axis: step.axis, sourceStart: index(step.sourceStart), destinationStart: index(step.destinationStart),
          target: sheet(step.target, budget), lane: {start: shift.orthogonalStart, end: shift.orthogonalEnd},
          ...(step.relocate === false ? {relocate: false as const} : {}),
          splice: {kind: shift.kind, size: shift.size, index: shift.index, count: shift.count}});
        continue;
      }
      const splice = new AxisSplice(raw.kind, index(raw.size), index(raw.index), index(raw.count));
      transforms.push({kind: "structural", axis: step.axis, sourceStart: index(step.sourceStart), destinationStart: index(step.destinationStart),
        target: sheet(step.target, budget), ...(step.retainNameDonor ? {retainNameDonor: true} : {}),
        ...(step.generatedRegions === undefined ? {} : {generatedRegions: decodeDocumentGeneratedReferenceRegions(step.generatedRegions, step.axis, splice, budget)}), splice: {kind: splice.kind, size: splice.size, index: splice.index, count: splice.count}});
    }
  }
  let start = {...range.start}, end = {...range.end}, replayHostId = hostId;
  for (let i = transforms.length - 1; i >= 0; i--) {
    budget.charge("maxDependencyEdges", 1);
    const step = transforms[i];
    if (step.kind === "move") {
      if (step.relocate) {
        if (replayHostId !== step.nameScope.targetSheetId) throw new TypeError("Inconsistent formula move host transition.");
        const inverse = (cell: typeof start) => ({row: index(cell.row + step.sourceRange.start.row - step.targetStart.row),
          col: index(cell.col + step.sourceRange.start.col - step.targetStart.col)});
        start = inverse(start); end = inverse(end);
        if (start.row < step.sourceRange.start.row || end.row > step.sourceRange.end.row
          || start.col < step.sourceRange.start.col || end.col > step.sourceRange.end.col)
          throw new TypeError("Formula move coverage is outside its source range.");
        replayHostId = step.nameScope.sourceSheetId;
      }
      continue;
    }
    if (step.kind === "rehost") {
      if (replayHostId !== step.target.id) throw new TypeError("Inconsistent formula binding host transition.");
      replayHostId = step.source.id; continue;
    }
    if (step.kind === "renameName") {
      budget.charge("maxDependencyEdges", step.sheets.length);
      if (!step.sheets.some(sheet => sheet.id === replayHostId)) throw new TypeError("Missing defined-name rename host.");
      continue;
    }
    if (step.kind === "convertTableToRange" || step.kind === "renameSheet" || step.kind === "deleteSheet" || step.kind === "renameTable" || step.kind === "renameTableColumns" || step.kind === "invalidateTableColumns" || step.kind === "renameWorkbook") continue;
    const axis = step.axis;
    if (step.kind === "copy") {
      start = {...start, [axis]: step.sourceIndex}; end = {...end, [axis]: step.sourceIndex};
      continue;
    }
    const first = index(step.sourceStart + (start[axis] - step.destinationStart));
    const last = index(step.sourceStart + (end[axis] - step.destinationStart));
    if (step.kind === "translate") {
      start = {...start, [axis]: first}; end = {...end, [axis]: last};
      continue;
    }
    if (step.lane) {
      const shift = new CellShift(step.splice.kind, axis, step.splice.size, step.splice.index, step.splice.count, step.lane.start, step.lane.end);
      const source = {start: {...start, [axis]: first}, end: {...end, [axis]: last}};
      const local = step.relocate !== false && replayHostId === step.target.id;
      if (local && shift.affects(source) && shift.laneRelation(source) === "partial")
        throw new TypeError("Cell shift formula coverage crosses displacement lanes.");
      const mapped = local ? shift.mapRange(source) : source;
      if (!mapped || mapped.start.row !== start.row || mapped.start.col !== start.col
        || mapped.end.row !== end.row || mapped.end.col !== end.col
        || mapped.end[axis] - mapped.start[axis] !== last - first)
        throw new TypeError("Inconsistent cell shift formula binding displacement.");
      // Equal endpoint spans alone do not prove survival when clipping and
      // expansion cancel: both original endpoints must map exactly as stored.
      for (const key of ["start", "end"] as const) {
        const point = local ? shift.mapCoordinate(source[key]) : source[key];
        if (!point || point.row !== mapped[key].row || point.col !== mapped[key].col)
          throw new TypeError("Invalid cell shift formula endpoint.");
      }
      start = source.start; end = source.end;
      continue;
    }
    const splice = new AxisSplice(step.splice.kind, step.splice.size, step.splice.index, step.splice.count);
    if (step.retainNameDonor && (replayHostId !== step.target.id || first !== 0 || last !== 0))
      throw new TypeError("Invalid retained name donor coverage.");
    const mapped = !step.retainNameDonor && replayHostId === step.target.id ? splice.mapInterval(first, last) : [first, last];
    if (!mapped || mapped[0] !== start[axis] || mapped[1] !== end[axis]
      || mapped[1] - mapped[0] !== last - first) throw new TypeError("Inconsistent formula binding displacement.");
    start = {...start, [axis]: first}; end = {...end, [axis]: last};
  }
  let referenceHostId = basis.referenceHost?.id ?? replayHostId;
  for (const step of transforms) {
    budget.charge("maxDependencyEdges", 1);
    if (step.kind === "rehost") {replayHostId = step.target.id; referenceHostId = step.target.id;}
    if (step.kind === "move" && step.relocate) {
      replayHostId = step.nameScope.targetSheetId;
      if (!step.preserveReferenceHost) referenceHostId = replayHostId;
    }
    if (step.kind === "deleteSheet" && (step.sheetId === replayHostId || step.sheetId === referenceHostId))
      throw new TypeError("Formula binding retained a deleted host.");
  }
  return ownData<StructuralFormulaBinding>({range, basis, transforms});
}


/** Validate a complete program set for one formula slot of one logical rule.
 * Exact integer areas detect overlapping programs; canonical unions establish
 * coverage equality independently of rectangle partitioning or input order. */
export function decodeDocumentFormulaBindings(input: unknown, hostId: string,
  coverage: readonly Immutable<SelectionRange>[], grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, allowDeferred = false) {
  if (![grid.rows, grid.cols].every(n => Number.isSafeInteger(n) && n > 0)) throw new TypeError("Invalid formula binding grid.");
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Invalid formula binding list.");
  budget.charge("maxMaterializedCells", input.length + coverage.length);
  const bindings: Immutable<StructuralFormulaBinding>[] = [];
  const ranges: SelectionRange[] = [];
  for (let i = 0; i < input.length; i++) {
    const field = Object.getOwnPropertyDescriptor(input, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid formula binding list entry.");
    const binding = decodeDocumentFormulaBinding(field.value, hostId, grid, budget, allowDeferred);
    bindings.push(binding);
    ranges.push({start: {...binding.range.start}, end: {...binding.range.end}});
  }
  const expectedRanges: SelectionRange[] = [];
  for (const range of coverage) {
    budget.charge("maxCellReads", 1);
    const first = point(range.start), last = point(range.end);
    const start = {row: Math.min(first.row, last.row), col: Math.min(first.col, last.col)};
    const end = {row: Math.max(first.row, last.row), col: Math.max(first.col, last.col)};
    if (end.row >= grid.rows || end.col >= grid.cols) throw new TypeError("Invalid formula rule coverage.");
    expectedRanges.push({start, end});
  }
  const actual = unionRuleRanges(ranges, budget), expected = unionRuleRanges(expectedRanges, budget);
  function area(items: readonly SelectionRange[]) {
    let result = 0n;
    for (const range of items) {
      budget.charge("maxDependencyEdges", 1);
      result += BigInt(range.end.row - range.start.row + 1) * BigInt(range.end.col - range.start.col + 1);
    }
    return result;
  }
  if (area(ranges) !== area(actual)) throw new TypeError("Overlapping formula bindings.");
  if (actual.length !== expected.length) throw new TypeError("Incomplete or excess formula binding coverage.");
  for (let i = 0; i < actual.length; i++) {
    budget.charge("maxDependencyEdges", 1);
    if (actual[i].start.row !== expected[i].start.row || actual[i].start.col !== expected[i].start.col
      || actual[i].end.row !== expected[i].end.row || actual[i].end.col !== expected[i].end.col)
      throw new TypeError("Incomplete or excess formula binding coverage.");
  }
  return ownData(bindings);
}
