import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { CellShift } from "../internal/cell-shift";
import { CellEditor } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import { createEmptyWorkbook } from "../model/create-workbook";
import { createCalculationBudget, resolveCalculationLimits, type CalculationBudget } from "../model/calculation-limits";
import { checkCellShiftCommandProtection as check } from "../features/cell-shift-command-protection";
import { prepareCellShiftGeneratedOwners as prepareGenerated } from "../features/cell-shift-generated-owners";
import { WorkbookRuntime } from "../WorkbookRuntime";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const prepareCellShiftGeneratedOwners = (state: ReturnType<WorkbookRuntime["read"]>["state"], sheetId: string, shift: CellShift, limits: CalculationBudget) =>
  prepareGenerated({spills: state.calculation.spillAnchors[sheetId] ?? null, pivots: state.document.pivotTables, results: state.calculation.pivots}, sheetId, shift, limits);

it("preserves local insertion policy and requires original editable coverage for deletion", () => {
  const base = createEmptyWorkbook({rows: 10, cols: 10}).document.sheets["sheet-1"];
  const source = ownData({...base, protection: {permissions: {...defaults, insertRows: true, deleteRows: true}, editableRanges: [
    {name: "Open", access: {kind: "open" as const}, ranges: [range(1, 1, 9, 1), range(1, 1, 9, 1)]},
    {name: "Password", access: {kind: "password" as const, verifier: {kind: "legacy" as const, hash: "ABCD"}}, ranges: [range(1, 2, 9, 2)]},
  ]}});
  expect(check(source, new CellShift("insert", "row", 10, 1, 2, 1, 2), budget())).toBeUndefined();
  expect(check(source, new CellShift("insert", "col", 10, 1, 2, 1, 2), budget())).toBeUndefined();
  expect(check(source, new CellShift("delete", "row", 10, 1, 2, 1, 1), budget())).toBeUndefined();
  const shift = new CellShift("delete", "row", 10, 1, 2, 1, 2);
  expect(check(source, shift, budget())).toMatchObject({code: "worksheetProtected"});
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 1; row <= 9; row++) editor.set(row, 2, {content: {kind: "literal", input: "", value: null}, format: {locked: false}});
  expect(check(ownData({...source, cells: editor.finish().cells}), shift, budget())).toBeUndefined();
  // Coverage at the future destination cannot grant access to deleted cells.
  expect(check(source, new CellShift("delete", "row", 10, 0, 1, 1, 1), budget())).toMatchObject({code: "worksheetProtected"});
});

it("authorizes a billion-cell open lane with metadata-bounded work", () => {
  const base = createEmptyWorkbook({rows: 1_000_000_000, cols: 10}).document.sheets["sheet-1"];
  const source = ownData({...base, protection: {permissions: {...defaults, deleteRows: true}, editableRanges: [
    {name: "Open", access: {kind: "open" as const}, ranges: [range(0, 1, 999_999_999, 1)]},
  ]}});
  expect(check(source, new CellShift("delete", "row", 1_000_000_000, 0, 1_000_000_000, 1, 1),
    budget({maxCellReads: 5, maxMaterializedCells: 10, maxDependencyEdges: 100}))).toBeUndefined();
});

it("rejects every affected spill while leaving unrelated lanes and the retained runtime intact", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 2, input: "={1,2;3,4}"}]})).status).toBe("committed");
  const before = runtime.read();
  expect(before.state.calculation.spillAnchors["sheet-1"]).not.toBeNull();
  for (const axis of ["row", "col"] as const) {
    const index = axis === "row" ? 4 : 2, orthogonal = axis === "row" ? 2 : 4, size = axis === "row" ? 20 : 10;
    expect(() => prepareCellShiftGeneratedOwners(before.state, "sheet-1",
      new CellShift("insert", axis, size, 0, 1, orthogonal, orthogonal + 1), budget())).toThrow("spill");
    expect(() => prepareCellShiftGeneratedOwners(before.state, "sheet-1",
      new CellShift("delete", axis, size, index + 1, 1, orthogonal, orthogonal), budget())).toThrow("spill");
    expect(prepareCellShiftGeneratedOwners(before.state, "sheet-1",
      new CellShift("insert", axis, size, 0, 1, 8, 8), budget())).toBe(before.state.document.pivotTables);
  }
  expect(runtime.read()).toBe(before);
});

it("moves complete retained Pivot output and rejects edits that split, cut or overflow it", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 20}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "P", sheetId: "sheet-2", anchor: {row: 5, col: 3},
    source: {kind: "range", sheetId: "sheet-1", range: range(0, 0, 2, 1), fieldIds: ["group", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const before = runtime.read(), layout = before.state.calculation.pivots["pivot-1"].layout;
  expect(layout.width).toBeGreaterThan(1); expect(layout.height).toBeGreaterThan(1);
  for (const axis of ["row", "col"] as const) {
    const size = axis === "row" ? 30 : 20, index = axis === "row" ? 5 : 3;
    const other = axis === "row" ? 3 : 5, span = axis === "row" ? layout.width : layout.height;
    const shift = new CellShift("insert", axis, size, 0, 2, other, other + span - 1);
    const next = prepareCellShiftGeneratedOwners(before.state, "sheet-2", shift, budget());
    expect(next["pivot-1"].anchor[axis]).toBe(index + 2);
    expect(next["pivot-1"].definition).toBe(before.state.document.pivotTables["pivot-1"].definition);
    expect(() => prepareCellShiftGeneratedOwners(before.state, "sheet-2",
      new CellShift("insert", axis, size, 0, 1, other, other), budget())).toThrow("split");
    for (const kind of ["insert", "delete"] as const)
      expect(() => prepareCellShiftGeneratedOwners(before.state, "sheet-2",
        new CellShift(kind, axis, size, index + 1, 1, other, other + span - 1), budget())).toThrow("inside Pivot");
    expect(() => prepareCellShiftGeneratedOwners(before.state, "sheet-2",
      new CellShift("insert", axis, size, index, size - index, other, other + span - 1), budget())).toThrow("discard Pivot");
    expect(() => prepareCellShiftGeneratedOwners(before.state, "sheet-2", shift, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  }
  expect(runtime.read()).toBe(before);
});
