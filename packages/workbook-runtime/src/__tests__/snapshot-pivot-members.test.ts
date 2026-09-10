import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createWorkbookSnapshot} from "../create-workbook-snapshot";
import {createFormulaEnvironment} from "../formula-environment";
import {resolveCalculationLimits} from "../model/calculation-limits";
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 100, cols: 20}, error => {throw error;});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [["Region", "City", "Sales"], ["East", "Boston", "20"], ["East", "Cambridge", "10"], ["West", "Miami", "30"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 10, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "city", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return runtime;
}
const range = {start: {row: 10, col: 5}, end: {row: 20, col: 8}};
it("reads immutable, range-bounded member controls from retained results without refreshing", async () => {
  const runtime = await fixture(), snapshot = runtime.snapshot(), controls = snapshot.pivotMemberControls("sheet-1", range);
  expect(controls.map(member => [member.label, member.row, member.col, member.axis, member.expanded])).toEqual([["East",11,5,"row",true],["West",13,5,"row",true]]);
  expect(Object.isFrozen(controls)).toBe(true); expect(Reflect.set(controls[0], "expanded", false)).toBe(false);
  expect(snapshot.pivotMemberControls("sheet-1", {start: {row: 11, col: 5}, end: {row: 11, col: 5}})).toEqual([controls[0]]);
  expect(snapshot.pivotMemberControls("sheet-1", {start: {row: 0, col: 0}, end: {row: 2, col: 2}})).toEqual([]);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "Changed source"}]});
  expect(runtime.snapshot().pivotEditor("pivot-1")?.retained?.sourceChanged).toBe(true);
  expect(runtime.snapshot().pivotMemberControls("sheet-1", range)).toEqual(controls);
  const pivot = runtime.snapshot().pivotEditor("pivot-1")!.report;
  await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: pivot.id, definition: {...pivot.definition, collapsedRowMemberIds: [controls[0].memberId]}}]});
  expect(runtime.snapshot().pivotMemberControls("sheet-1", range)[0]).toMatchObject({expanded: false, label: "East"});
  expect(snapshot.pivotMemberControls("sheet-1", range)).toEqual(controls);
  expect(() => snapshot.pivotMemberControls("missing", range)).toThrow();
  expect(() => snapshot.pivotMemberControls("sheet-1", {...range, sheet: "Other"})).toThrow();
  expect(() => snapshot.pivotMemberControls("sheet-1", {start: {row: -1, col: 0}, end: {row: 0, col: 0}})).toThrow();
  runtime.dispose();
});
it("does not publish a partial member index after a budget failure and bounds cached reads", async () => {
  const runtime = await fixture(), version = runtime.read(), environment = createFormulaEnvironment([]);
  const limited = createWorkbookSnapshot(version, resolveCalculationLimits({maxCellReads: 2}), environment);
  expect(() => limited.pivotMemberControls("sheet-1", range)).toThrow("maxCellReads");
  const complete = runtime.snapshot().pivotMemberControls("sheet-1", range);
  expect(complete).toHaveLength(2);
  const cached = createWorkbookSnapshot(version, resolveCalculationLimits({maxCellReads: 3, maxMaterializedCells: 1}), environment);
  expect(cached.pivotMemberControls("sheet-1", {start: {row: 11, col: 5}, end: {row: 11, col: 5}})).toEqual([complete[0]]);
  expect(() => cached.pivotMemberControls("sheet-1", range)).toThrow("Calculation limit");
  expect(runtime.read()).toBe(version); runtime.dispose();
});
