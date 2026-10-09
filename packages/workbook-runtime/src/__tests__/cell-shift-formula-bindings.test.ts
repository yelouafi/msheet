import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import { prepareCellShiftValidationRules } from "../features/cell-shift-validation-rules";
import { CellShift } from "../internal/cell-shift";
import { AxisSplice } from "../internal/axis-splice";
import { prepareCellShiftFormulaBindings, extendCellShiftFormulaBindings } from "../features/cell-shift-formula-bindings";
import { readStructuralFormulaBinding, extendStructuralFormulaBindings, renameStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { rewriteCellShiftFormulaReferences } from "../features/cell-shift-formula-references";
import { rewriteStructuralFormulaReferences } from "../features/structural-formula-references";
import { decodeDocumentFormulaBinding, decodeDocumentFormulaBindings } from "../features/document-formula-binding";
import { copySheetFormulaBindings } from "../features/sheet-copy-bindings";
import type { StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { Immutable } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "../index";
import { ownData } from "../internal/owned-data";
import { exportWorkbookDocument } from "../export-workbook-document";
import { prepareCellShiftSheetBase } from "../prepare-cell-shift-sheet-base";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { createFormulaEnvironment } from "../formula-environment";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"};
const range = {start: {row: 0, col: 0}, end: {row: 8, col: 8}};
const basis = {formula: "=SUM(A3:$D$6)", anchor: {row: 0, col: 0}, host, target: host};
function read(bindings: readonly Immutable<StructuralFormulaBinding>[], cell: {row: number; col: number}) {
  const found = bindings.filter(binding => cell.row >= binding.range.start.row && cell.row <= binding.range.end.row
    && cell.col >= binding.range.start.col && cell.col <= binding.range.end.col);
  expect(found).toHaveLength(1);
  return readStructuralFormulaBinding(found[0], cell, budget());
}

it("matches pointwise surviving formula instances for both axes, clipping, lane edges and reversed references", () => {
  for (const axis of ["row", "col"] as const) for (const kind of ["insert", "delete"] as const)
    for (const formula of ["=A3+$C$3", "=SUM(A6:$B$2)", "=Data!B3+Other!B3"]) {
      const shift = new CellShift(kind, axis, 10, 3, 2, 2, 5), input = {...basis, formula};
      const bindings = prepareCellShiftFormulaBindings(input, [range, range], shift, budget());
      const decoded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(bindings)), host.id,
        bindings.map(binding => binding.range), {rows: 10, cols: 10}, budget());
      for (let row = 0; row <= 8; row++) for (let col = 0; col <= 8; col++) {
        const destination = shift.mapCoordinate({row, col});
        if (!destination) continue;
        const instantiated = translateFormulaReferences(formula, row, col);
        const expected = rewriteCellShiftFormulaReferences(instantiated, host.name, host.name, shift, budget());
        expect(read(decoded, destination)).toBe(expected);
      }
    }
});

it("inherits interior inserted rule cells only inside the lane, using the resolved neighboring donor", () => {
  for (const axis of ["row", "col"] as const) {
    const shift = new CellShift("insert", axis, 10, 3, 2, 2, 5), other = axis === "row" ? "col" : "row";
    const bindings = prepareCellShiftFormulaBindings(basis, [range], shift, budget());
    for (const index of [3, 4]) for (let orthogonal = 0; orthogonal <= 8; orthogonal++) {
      const cell = {row: 0, col: 0, [axis]: index, [other]: orthogonal};
      if (orthogonal < 2 || orthogonal > 5) {
        expect(read(bindings, cell)).toBe(rewriteCellShiftFormulaReferences(
          translateFormulaReferences(basis.formula, cell.row, cell.col), host.name, host.name, shift, budget()));
      } else {
        const donor = {...cell, [axis]: 2};
        const resolved = rewriteCellShiftFormulaReferences(translateFormulaReferences(basis.formula, donor.row, donor.col), host.name, host.name, shift, budget());
        expect(read(bindings, cell)).toBe(translateFormulaReferences(resolved, cell.row - donor.row, cell.col - donor.col));
      }
    }
    const boundary = prepareCellShiftFormulaBindings(basis, [range], new CellShift("insert", axis, 10, 0, 2, 2, 5), budget());
    const point = {row: 0, col: 0, [axis]: 0, [other]: 2};
    expect(boundary.some(binding => point.row >= binding.range.start.row && point.row <= binding.range.end.row
      && point.col >= binding.range.start.col && point.col <= binding.range.end.col)).toBe(false);
  }
});

it("replays successive local shifts, whole-axis edits, sheet rename and copy in their original order", () => {
  const input = {...basis, formula: "=SUM(Data!A3:Data!$D$6)"};
  const first = new CellShift("insert", "row", 10, 3, 1, 2, 5);
  const second = new CellShift("delete", "col", 10, 1, 2, 4, 8);
  const third = new AxisSplice("insert", 10, 2, 1);
  const initial = prepareCellShiftFormulaBindings(input, [range], first, budget());
  const shifted = extendCellShiftFormulaBindings(initial, host, second, budget());
  const final = extendStructuralFormulaBindings(shifted, host, "row", third, budget());
  for (let row = 0; row <= 8; row++) for (let col = 0; col <= 8; col++) {
    const point = first.mapCoordinate({row, col});
    if (!point) continue;
    let formula = rewriteCellShiftFormulaReferences(translateFormulaReferences(input.formula, row, col), "Data", "Data", first, budget());
    const destination = second.mapCoordinate(point);
    if (!destination) continue;
    formula = rewriteCellShiftFormulaReferences(formula, "Data", "Data", second, budget());
    formula = rewriteStructuralFormulaReferences(formula, "Data", "Data", "row", third, budget());
    const finalRow = third.mapIndex(destination.row);
    if (finalRow === null) continue;
    expect(read(final, {...destination, row: finalRow})).toBe(formula);
  }
  const renamed = renameStructuralFormulaBindings(final, host.id, "Data", "Renamed", budget());
  const copied = copySheetFormulaBindings(renamed, {source: {id: "s", name: "Renamed"}, target: {id: "copy", name: "Copy"}, tables: [], pivotIds: {}}, budget());
  const reloaded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(copied)), "copy", copied.map(binding => binding.range), {rows: 10, cols: 10}, budget());
  for (const [index, binding] of reloaded.entries())
    expect(readStructuralFormulaBinding(binding, binding.range.start, budget()))
      .toBe(readStructuralFormulaBinding(final[index], binding.range.start, budget()).replaceAll("Data!", "Copy!"));
  expect(initial).toHaveLength(7);
  expect(initial.every(binding => binding.transforms.length <= 2)).toBe(true);
});

it("keeps foreign-host and billion-cell bindings compact with bounded preparation and replay", () => {
  const shift = new CellShift("delete", "row", 1_000_000_000, 5, 2, 1, 1);
  const coverage = [{start: {row: 0, col: 0}, end: {row: 999_999_999, col: 9}}];
  const bindings = prepareCellShiftFormulaBindings({...basis, formula: "=Data!$B6", host: {id: "other", name: "Other"}}, coverage, shift,
    budget({maxMaterializedCells: 20, maxCellReads: 20, maxDependencyEdges: 100}));
  expect(bindings).toHaveLength(1);
  expect(read(bindings, {row: 100_000_000, col: 0})).toBe("=Data!$B100000004");
  const local = prepareCellShiftFormulaBindings(basis, coverage, shift, budget({maxMaterializedCells: 100, maxCellReads: 100, maxDependencyEdges: 100}));
  expect(local.length).toBeLessThanOrEqual(9);
  expect(() => prepareCellShiftFormulaBindings(basis, coverage, shift, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(() => readStructuralFormulaBinding(bindings[0], {row: 0, col: 0}, budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
});

it("rejects fabricated lane crossings, deleted instances, overflow and accessor-owned transform data", () => {
  const shift = new CellShift("insert", "row", 10, 3, 2, 2, 5);
  const bindings = prepareCellShiftFormulaBindings(basis, [range], shift, budget());
  const valid = bindings.find(binding => binding.range.start.row === 5 && binding.range.start.col === 2)!;
  expect(valid).toBeDefined();
  const plain = () => JSON.parse(JSON.stringify(valid));
  const crossed = plain(); crossed.range.start.col = 0;
  expect(() => decodeDocumentFormulaBinding(crossed, "s", {rows: 10, cols: 10}, budget())).toThrow("lanes");
  const missing = plain(); missing.transforms[0].splice.kind = "delete";
  expect(() => decodeDocumentFormulaBinding(missing, "s", {rows: 10, cols: 10}, budget())).toThrow();
  const overflow = plain(); overflow.transforms[0].splice.count = 10;
  expect(() => decodeDocumentFormulaBinding(overflow, "s", {rows: 10, cols: 10}, budget())).toThrow();
  const generated = plain(); generated.transforms[0].generatedRegions = [];
  expect(() => decodeDocumentFormulaBinding(generated, "s", {rows: 10, cols: 10}, budget())).toThrow("generated-region");
  let calls = 0; const accessor = plain(); Object.defineProperty(accessor.transforms[0].lane, "start", {get() {calls++; return 2;}});
  expect(() => decodeDocumentFormulaBinding(accessor, "s", {rows: 10, cols: 10}, budget())).toThrow();
  expect(calls).toBe(0);
});

it("retains validation behavior through public reload and a subsequent whole-axis command", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 1, input: "8"}]});
  const state = runtime.read().state, sheet = state.document.sheets["sheet-1"];
  const host = {id: sheet.id, name: sheet.name}, formula = "=$B3>3", anchor = {row: 0, col: 0};
  const shift = new CellShift("insert", "row", 10, 1, 1, 1, 1);
  const rules = prepareCellShiftValidationRules([{id: "validation-1", ranges: [{start: anchor, end: {row: 5, col: 2}}],
    condition: {kind: "customFormula", formula, formulaAnchor: anchor}, allowBlank: false, invalidBehavior: "reject"}], host, host, shift, budget());
  const local = prepareCellShiftSheetBase(sheet, shift, budget());
  const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets, [sheet.id]: {...local.sheet,
    dataValidationRules: rules,
  }}}});
  const calculated = prepareCalculatedState(candidate, {[sheet.id]: local.changes}, createFormulaEnvironment([]), resolveCalculationLimits(), new Date(0), budget());
  if (calculated.status !== "prepared") throw new Error(JSON.stringify(calculated));
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(ownData(calculated.state), budget()), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: sheet.id, writes: [{row: 0, col: 0, input: "1"}]})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: sheet.id, writes: [{row: 1, col: 0, input: "1"}]})).status).toBe("rejected");
  expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId: sheet.id, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: sheet.id, writes: [{row: 1, col: 0, input: "2"}]})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: sheet.id, writes: [{row: 2, col: 0, input: "2"}]})).status).toBe("rejected");
});
