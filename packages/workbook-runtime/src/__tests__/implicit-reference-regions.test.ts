import {expect, it, vi} from "vitest";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {copySheetFormulaBindings} from "../features/sheet-copy-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"}, grid = {rows: 3, cols: 3};
const input = () => ({range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}},
  basis: {formula: "=[@Removed]+Other[Removed]", anchor: {row: 0, col: 0}, host, target: host},
  transforms: [{kind: "invalidateTableColumns", tables: [], implicitRanges: [{sheetId: host.id,
    range: {start: {row: 0, col: 1}, end: {row: 0, col: 1}}, columnNames: ["Removed"]}]}]});

it("retains implicit invalidation regions through decoding and sheet copying without touching explicit references", () => {
  const source = input(), decoded = decodeDocumentFormulaBinding(source, host.id, grid, budget());
  expect(decoded).toEqual(source);
  expect(readStructuralFormulaBinding(decoded, {row: 0, col: 1}, budget())).toBe("=#REF!+Other[Removed]");
  for (const col of [0, 2]) expect(readStructuralFormulaBinding(decoded, {row: 0, col}, budget())).toBe("=[@Removed]+Other[Removed]");
  source.transforms[0].implicitRanges[0].columnNames[0] = "Other";
  expect(readStructuralFormulaBinding(decoded, {row: 0, col: 1}, budget())).toBe("=#REF!+Other[Removed]");
  const target = {id: "copy", name: "Copied"};
  const copied = copySheetFormulaBindings([decoded], {source: host, target, tables: [], pivotIds: {}}, budget())[0];
  expect(copied.transforms[0]).toMatchObject({implicitRanges: [{sheetId: target.id}]});
  const reloaded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(copied)), target.id, grid, budget());
  expect(reloaded).toEqual(copied);
  expect(readStructuralFormulaBinding(reloaded, {row: 0, col: 1}, budget())).toBe("=#REF!+Other[Removed]");
  for (const col of [0, 2]) expect(readStructuralFormulaBinding(reloaded, {row: 0, col}, budget())).toBe("=[@Removed]+Other[Removed]");
  const old = input(); delete (old.transforms[0] as {implicitRanges?: unknown}).implicitRanges;
  expect(readStructuralFormulaBinding(decodeDocumentFormulaBinding(old, host.id, grid, budget()), {row: 0, col: 1}, budget())).toBe("=[@Removed]+Other[Removed]");
});

it("rejects malformed historical regions and bounded decoding failures without invoking getters", () => {
  for (const mutate of [
    (value: ReturnType<typeof input>) => {value.transforms[0].implicitRanges[0].sheetId = " ";},
    (value: ReturnType<typeof input>) => {value.transforms[0].implicitRanges[0].range.end.col = 0;},
    (value: ReturnType<typeof input>) => {value.transforms[0].implicitRanges[0].range.start.row = -1;},
    (value: ReturnType<typeof input>) => {value.transforms[0].implicitRanges[0].columnNames[0] = " ";},
  ]) {const value = input(); mutate(value); expect(() => decodeDocumentFormulaBinding(value, host.id, grid, budget())).toThrow();}
  const getter = vi.fn(), hostile = input(); Object.defineProperty(hostile.transforms[0], "implicitRanges", {get: getter});
  expect(() => decodeDocumentFormulaBinding(hostile, host.id, grid, budget())).toThrow(); expect(getter).not.toHaveBeenCalled();
  for (const limits of [{maxMaterializedCells: 1}, {maxExpressionSteps: 1}])
    expect(() => decodeDocumentFormulaBinding(input(), host.id, grid, budget(limits))).toThrow("Calculation limit");
});

it("captures the two-dimensional outside complement without enumerating a large rule area", async () => {
  const {WorkbookRuntime} = await import("../WorkbookRuntime");
  const {createTableRemovalRuleTransform} = await import("../features/table-removal-rule-transform");
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 2, col: 2, input: "Removed"}, {row: 2, col: 3, input: "Valid"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "T", start: {row: 2, col: 2}, end: {row: 4, col: 3}})).status).toBe("committed");
    const tables = runtime.read().state.document.tables, table = tables["table-1"], host = {id: "sheet-1", name: "Sheet1"};
    const transform = createTableRemovalRuleTransform(tables, [{tableId: table.id, sheetId: host.id, tableName: table.name,
      range: table.range, columnNames: ["Removed"], entireTable: false}], budget({maxCellReads: 100, maxMaterializedCells: 100}));
    const step = transform({formula: "=[@Removed]", bindings: [{range: {start: {row: 0, col: 0}, end: {row: 999999, col: 999999}},
      basis: {formula: "=[@Removed]", anchor: {row: 0, col: 0}, host, target: host}, transforms: []}]}, host.id);
    expect(step.implicitRanges).toHaveLength(4);
    for (let row = 0; row < 8; row++) for (let col = 0; col < 8; col++) {
      const count = step.implicitRanges!.filter(({range}) => row >= range.start.row && row <= range.end.row
        && col >= range.start.col && col <= range.end.col).length;
      expect(count).toBe(row >= 2 && row <= 4 && col >= 2 && col <= 3 ? 0 : 1);
    }
  } finally {runtime.dispose();}
});
