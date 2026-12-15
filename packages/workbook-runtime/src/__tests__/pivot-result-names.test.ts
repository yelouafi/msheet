import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import { preparePivotResultNames } from "../features/pivot-result-names";
import type { CalculatedCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

async function fixture(refreshPolicy: "manual" | "onSourceChange" = "manual") {
  const runtime = new WorkbookRuntime({rows: 30, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setPivotResult", name: "ReportValues", pivotId: "pivot-1", comment: "Durable report"})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 15, col: 0, input: "=ROWS(ReportValues)"}]});
  return runtime;
}
const name = (runtime: WorkbookRuntime) => Object.values(runtime.read().state.document.namedRanges)[0];
const value = (runtime: WorkbookRuntime) => {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], 15, 0);
  return cell.present ? cell.value.value : undefined;
};

it("retains manual name coverage until refresh and updates dependent formulas atomically", async () => {
  const runtime = await fixture(), oldName = name(runtime), oldValue = value(runtime);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "East"}]});
  expect(name(runtime)).toBe(oldName); expect(value(runtime)).toEqual(oldValue);
  const before = runtime.read().state;
  const publications: unknown[] = [];
  const unsubscribe = runtime.subscribe(() => {
    const height = runtime.read().state.calculation.pivots["pivot-1"].layout.height;
    publications.push({height, rangeHeight: name(runtime).end.row - name(runtime).start.row + 1, value: value(runtime)});
  });
  const outcome = await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(outcome.status).toBe("committed");
  const height = runtime.read().state.calculation.pivots["pivot-1"].layout.height;
  expect(publications).toEqual([{height, rangeHeight: height, value: {kind: "number", value: height}}]);
  unsubscribe();
  expect(name(runtime).end.row).toBeLessThan(oldName.end.row);
  if (outcome.status !== "committed") throw new Error("Expected commit");
  const after = runtime.read().state;
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("moves names with their Pivot and removes them on deletion with exact history", async () => {
  const runtime = await fixture(), originalValue = value(runtime);
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-1", anchor: {row: 5, col: 5}}]})).status).toBe("committed");
  expect(name(runtime)).toMatchObject({sheetId: "sheet-1", start: {row: 5, col: 5}, comment: "Durable report", source: {kind: "pivotTableResult", pivotTableId: "pivot-1"}});
  expect(value(runtime)).toEqual(originalValue);
  const before = runtime.read().state;
  const removed = await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(removed.status).toBe("committed");
  expect(runtime.read().state.document.namedRanges).toEqual({});
  // Excel 16.114, 2026-10-20: ROWS(MissingName) propagates #NAME?.
  expect(value(runtime)).toMatchObject({kind: "error", type: "#NAME?"});
  if (removed.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(removed.commit.history, "undo"); expect(runtime.read().state).toBe(before);
});

it("updates automatic result names and removes names with a deleted report sheet", async () => {
  const runtime = await fixture("onSourceChange"), oldName = name(runtime);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "East"}]})).status).toBe("committed");
  expect(name(runtime).end.row).toBeLessThan(oldName.end.row);
  expect(value(runtime)).toEqual({kind: "number", value: name(runtime).end.row + 1});
  expect((await runtime.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");
  expect(runtime.read().state.document.namedRanges).toEqual({});
  expect(value(runtime)).toMatchObject({kind: "error"});
});

it("discards a newly created Pivot-backed name when a later batch member fails", async () => {
  const runtime = await fixture(), before = runtime.read(); let publications = 0;
  runtime.subscribe(() => publications++);
  const outcome = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "name.setPivotResult", name: "AnotherReport", pivotId: "pivot-1"},
    {kind: "name.setPivotResult", name: "Broken", pivotId: "missing"},
  ]});
  expect(outcome.status).toBe("rejected"); expect(publications).toBe(0); expect(runtime.read()).toBe(before);
});

it("validates names and owners, supports scoped names and detaches explicit rectangular edits", async () => {
  const runtime = await fixture(), before = runtime.read();
  for (const patch of [{pivotId: "missing"}, {name: "A1"}, {scope: {kind: "worksheet" as const, sheetId: "missing"}}]) {
    expect((await runtime.execute({kind: "name.setPivotResult", name: "ReportValues", pivotId: "pivot-1", ...patch})).status).toBe("rejected");
  }
  expect(runtime.read()).toBe(before);
  expect((await runtime.execute({kind: "name.setPivotResult", name: "ReportValues", pivotId: "pivot-1", comment: "Durable report"})).status).toBe("unchanged");
  expect((await runtime.execute({kind: "name.setPivotResult", name: "LocalReport", pivotId: "pivot-1", scope: {kind: "worksheet", sheetId: "sheet-1"}})).status).toBe("committed");
  expect(Object.values(runtime.read().state.document.namedRanges).find(item => item.name === "LocalReport")?.scope).toEqual({kind: "worksheet", sheetId: "sheet-1"});
  await runtime.execute({kind: "name.setRange", name: "ReportValues", sheetId: "sheet-1", start: {row: 0, col: 0}});
  expect(Object.values(runtime.read().state.document.namedRanges).find(item => item.name === "ReportValues")).not.toHaveProperty("source");
});

it("preserves empty-result rectangles, structural sharing and budget failure isolation", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
  expect(preparePivotResultNames(state.document.namedRanges, state.document.pivotTables, state.calculation.pivots, budget())).toBe(state.document.namedRanges);
  expect(preparePivotResultNames(state.document.namedRanges, state.document.pivotTables, {"pivot-1": {layout: {width: 0, height: 0}}}, budget())).toBe(state.document.namedRanges);
  const names = {...state.document.namedRanges, extra: {...name(runtime), name: "Extra"}};
  expect(() => preparePivotResultNames(names, {}, {}, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(name(runtime)).toHaveProperty("source");
});
