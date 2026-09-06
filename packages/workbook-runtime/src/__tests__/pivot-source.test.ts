import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { preparePivotSource } from "../features/pivot-source";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { PivotSource } from "../model/workbook";
import type { AuthoredCell } from "../model/workbook";
import { CellEditor } from "../internal/cell-store";
import { preparePivotProjection } from "../features/pivot-projection";

const range = {start: {row: 0, col: 0}, end: {row: 2, col: 1}};
const source: PivotSource = {id: "source", kind: "range", revision: 1, sheetId: "sheet-1", range, fieldIds: ["__proto__", "amount"], refreshPolicy: "manual"};
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("captures candidate formula results and owns them independently of subsequent commands", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "West"}, {row: 1, col: 1, input: "=2+3"},
    {row: 2, col: 0, input: "East"}, {row: 2, col: 1, input: "7"},
  ]});
  const state = runtime.read().state;
  const captured = preparePivotSource({source, sheet: state.document.sheets["sheet-1"], calculatedCells: state.calculation.cells["sheet-1"], budget: budget()});
  expect(captured.records[0].amount).toEqual({kind: "number", value: 5});
  expect(captured.records[0].__proto__).toBe("West");
  expect(captured.sourceRows).toEqual([1, 2]);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "9"}]});
  expect(captured.records[0].amount).toEqual({kind: "number", value: 5});
  expect(Object.isFrozen(captured.records[0])).toBe(true);
  expect(() => preparePivotSource({source, sheet: state.document.sheets["sheet-1"], calculatedCells: null, budget: budget()})).toThrow("no candidate calculation");
});

it("captures table body rows and stable column IDs without including totals", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "West"}, {row: 0, col: 1, input: "3"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "5"},
    {row: 2, col: 0, input: "Totals"}, {row: 2, col: 1, input: "8"},
  ]});
  const state = runtime.read().state;
  const captured = preparePivotSource({source: {id: "source", kind: "table", revision: 1, tableId: "table", refreshPolicy: "manual"},
    sheet: state.document.sheets["sheet-1"], calculatedCells: state.calculation.cells["sheet-1"], budget: budget(),
    table: {id: "table", name: "Table", sheetId: "sheet-1", range, hasHeaders: false, showTotals: true, columns: [{id: "region", name: "Region", index: 0}, {id: "amount", name: "Amount", index: 1}]},
  });
  expect(captured.headerRow).toBeNull();
  expect(captured.sourceRows).toEqual([0, 1]);
  expect(captured.records.map(row => row.amount)).toEqual([{kind: "number", value: 3}, {kind: "number", value: 5}]);
});

it("reads spill values through formatted blank authored cells", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "={3;5}"}]});
  const state = runtime.read().state, sheet = state.document.sheets["sheet-1"];
  const cells = new CellEditor<AuthoredCell>(sheet.cells);
  cells.set(2, 0, {content: {kind: "literal", input: "", value: null}, format: {displayFormat: "0.00"}});
  const captured = preparePivotSource({source: {...source, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"]},
    sheet: {...sheet, cells: cells.finish().cells}, calculatedCells: state.calculation.cells["sheet-1"], budget: budget()});
  expect(captured.records.map(record => record.amount)).toEqual([{kind: "number", value: 3}, {kind: "number", value: 5}]);
  expect(captured.fields[0].displayFormat).toBe("0.00");
});

it("rejects source ownership mismatches and materialization beyond the command budget", () => {
  const state = new WorkbookRuntime({rows: 10, cols: 5}, () => {}).read().state;
  const input = {source, sheet: state.document.sheets["sheet-1"], calculatedCells: null, budget: budget()};
  expect(() => preparePivotSource({...input, sheet: undefined})).toThrow("source sheet");
  expect(() => preparePivotSource({...input, source: {id: "source", kind: "table", revision: 1, tableId: "missing", refreshPolicy: "manual"}})).toThrow("source table");
  const limited = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 5}));
  expect(() => preparePivotSource({...input, budget: limited})).toThrow("maxMaterializedCells");
  expect(limited.remaining("maxCellReads")).toBe(resolveCalculationLimits().maxCellReads);
  const readLimited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 1}));
  expect(() => preparePivotSource({...input, budget: readLimited})).toThrow("maxCellReads");
  expect(readLimited.remaining("maxCellReads")).toBe(0);
});

it("captures generated headers and values from the candidate projection", () => {
  const state = new WorkbookRuntime({rows: 10, cols: 5}, () => {}).read().state;
  const generated = preparePivotProjection([{id: "pivot", sheetId: "sheet-1", anchor: {row: 0, col: 0}, layout: {
    width: 1, height: 2, headerRowCount: 1, rowHeaderColumnCount: 0, cells: [
      {offset: {row: 0, col: 0}, role: "measureHeader", value: "Generated amount"},
      {offset: {row: 1, col: 0}, role: "value", value: {kind: "number", value: 7}},
    ],
  }}], {}, budget());
  const captured = preparePivotSource({source: {...source, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    sheet: state.document.sheets["sheet-1"], calculatedCells: null, generated: generated["sheet-1"], budget: budget()});
  expect(captured.fields[0].name).toBe("Generated amount");
  expect(captured.records[0].amount).toEqual({kind: "number", value: 7});
});
