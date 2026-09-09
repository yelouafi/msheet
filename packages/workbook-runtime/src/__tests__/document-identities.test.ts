import { expect, it } from "vitest";
import { createEmptyWorkbook } from "../model/create-workbook";
import { restoreDocumentIdentities } from "../restore-document-identities";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { WorkbookRuntime } from "../WorkbookRuntime";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));

it("restores sparse owner cursors and permits subsequent commands without collisions", () => {
  const state = createEmptyWorkbook(), sheet = state.document.sheets["sheet-1"];
  const document = ownData({...state.document, sheets: {"sheet-42": {...sheet, id: "sheet-42"}}, sheetOrder: ["sheet-42"],
    pivotSources: {"pivot-source-91": {id: "pivot-source-91", kind: "range" as const, revision: 1, refreshPolicy: "manual" as const,
      sheetId: "sheet-42", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]}}});
  const identities = restoreDocumentIdentities(document, {}, 19, budget());
  expect(identities).toMatchObject({nextSheet: 43, nextPivot: 92, nextBorderOrder: 19});
  const candidate = ownData({...state, document, identities, calculation: {...state.calculation, cells: {}, filteredRows: {"sheet-42": {}}}});
  const created = prepareWorkbookCommand({revision: 0, state: candidate}, {kind: "sheet.create", name: "New"}, createFormulaEnvironment([]));
  if (created.status !== "prepared") throw new Error(`Unexpected ${created.status}`);
  expect(created.state.document.sheets["sheet-43"].name).toBe("New");
  expect(created.state.identities.nextSheet).toBe(44);
  expect(document.sheets["sheet-42"].id).toBe("sheet-42");
});

it("reserves table-local generated column IDs across imported tables", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
  const document = runtime.read().state.document, table = document.tables["table-1"];
  const imported = ownData({...document, tables: {"table-27": {...table, id: "table-27", columns: [{...table.columns[0], id: "column-81"}]}}});
  expect(restoreDocumentIdentities(imported, {}, 1, budget())).toMatchObject({nextTable: 28, nextTableColumn: 82});
});

it("reserves historical source identities retained by manual Pivots", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  const state = runtime.read().state, pivot = state.calculation.pivots["pivot-1"];
  const historical = ownData({...pivot, sourceSnapshot: {...pivot.sourceSnapshot, sheetId: "sheet-90",
    source: {id: "pivot-source-70", kind: "table" as const, tableId: "table-80", revision: 1, refreshPolicy: "manual" as const}}});
  expect(restoreDocumentIdentities(state.document, {retained: historical}, 1, budget())).toMatchObject({nextSheet: 91, nextTable: 81, nextPivot: 71});
});

it("keeps noncanonical IDs distinct and saturates exhausted numeric namespaces", () => {
  const state = createEmptyWorkbook(), sheet = state.document.sheets["sheet-1"];
  for (const id of ["sheet-0009", "sheet-1e3", "external-sheet", "sheet-0"]) {
    const document = ownData({...state.document, sheets: {[id]: {...sheet, id}}, sheetOrder: [id]});
    expect(restoreDocumentIdentities(document, {}, 1, budget()).nextSheet).toBe(1);
  }
  for (const suffix of [String(Number.MAX_SAFE_INTEGER - 1)]) {
    const id = `sheet-${suffix}`, document = ownData({...state.document, sheets: {[id]: {...sheet, id}}, sheetOrder: [id]});
    expect(restoreDocumentIdentities(document, {}, 1, budget()).nextSheet).toBe(Number.MAX_SAFE_INTEGER);
  }
  for (const suffix of [String(Number.MAX_SAFE_INTEGER), "9007199254740992", "999999999999999999999999999999"]) {
    const id = `sheet-${suffix}`, document = ownData({...state.document, sheets: {[id]: {...sheet, id}}, sheetOrder: [id]});
    expect(() => restoreDocumentIdentities(document, {}, 1, budget())).toThrow("Unsafe generated document identity");
  }
  expect(() => restoreDocumentIdentities(state.document, {}, 0, budget())).toThrow(TypeError);
  expect(() => restoreDocumentIdentities(state.document, {}, 1, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
it("reserves inserted Pivot field IDs from live schemas and retained captures", async () => {
  const state = createEmptyWorkbook();
  const source = {id: "source", kind: "range" as const, sheetId: "sheet-1", revision: 1, refreshPolicy: "manual" as const,
    range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["pivot-field-27"]};
  expect(restoreDocumentIdentities(ownData({...state.document, pivotSources: {source}}), {}, 1, budget()).nextPivotField).toBe(28);
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {...source, kind: "range", fieldIds: ["pivot-field-81"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "pivot-field-81", caption: "Sum", summarizeBy: "sum"}]}});
  const current = runtime.read().state;
  expect(Object.keys(current.calculation.pivots)).toHaveLength(1);
  expect(restoreDocumentIdentities(state.document, current.calculation.pivots, 1, budget()).nextPivotField).toBe(82);
});
