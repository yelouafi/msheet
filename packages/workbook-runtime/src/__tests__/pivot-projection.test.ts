import { expect, it } from "vitest";
import { normalizePivotDefinition } from "@msheet/pivot";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { preparePivotCalculation } from "../features/pivot-calculation";
import { preparePivotProjection } from "../features/pivot-projection";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { prepareWorkbookCommand } from "../prepare-command";
import { prepareCandidatePivotOrder } from "../prepare-pivot-order";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData, type Immutable } from "../internal/owned-data";
import { readStoredCell } from "../internal/cell-store";
import { storeDomainData } from "../model/domain-data";
import { createCommandBudget, DEFAULT_CALCULATION_LIMITS as limits } from "../model/calculation-limits";
import type { CalculatedCell, WorkbookState } from "../model/workbook";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

const budget = () => createCommandBudget(limits);
const registry = createFormulaEnvironment([]);
const definition = storeDomainData(normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "value", caption: "Sum", summarizeBy: "sum"}]}));
function pivot(value: number) {
  const output = preparePivotCalculation({definition, locale: "en-US", source: storeDomainData({
    source: {id: "source", kind: "range" as const, revision: 1, sheetId: "sheet-1", range: {start: {row: 5, col: 0}, end: {row: 6, col: 0}}, fieldIds: ["value"]},
    sheetId: "sheet-1", fields: [{id: "value", name: "Value", kind: "number" as const, sourceColumn: 0}], records: [{value: {kind: "number" as const, value}}],
    sourceRows: [6], headerRow: 5, dataRange: {start: {row: 6, col: 0}, end: {row: 6, col: 0}},
  })});
  // Deliberately sparse layout verifies ownership of blank result positions.
  return ownData({...output, sourceRevision: 1, resultRevision: value, layout: {width: 2, height: 2, headerRowCount: 0, rowHeaderColumnCount: 0,
    cells: [{offset: {row: 0, col: 0}, value: {kind: "number" as const, value}, role: "value" as const}]}});
}
function derive(state: Immutable<WorkbookState>) {
  const prepared = prepareCalculatedState(state, {}, registry, limits, new Date(0), budget(), true);
  if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
  return ownData(prepared.state);
}
function value(state: Immutable<WorkbookState>, row: number, col: number) {
  const cell = readStoredCell<CalculatedCell>(state.calculation.cells["sheet-1"], row, col);
  return cell.present ? cell.value.value : null;
}
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=D1+1"}, {row: 0, col: 1, input: "=A1*2"}]});
  const original = runtime.read().state;
  const result = pivot(3);
  const candidate = ownData({...original, document: {...original.document,
    pivotSources: {source: {...result.sourceSnapshot.source, refreshPolicy: "manual" as const}},
    pivotTables: {pivot: {id: "pivot", name: "Pivot", sheetId: "sheet-1", sourceId: "source", anchor: {row: 0, col: 3}, definition}}}, calculation: {...original.calculation, pivots: {pivot: result}}});
  return {original, state: derive(candidate)};
}

it("invalidates actual value readers when generated output changes or disappears", async () => {
  const {original, state} = await fixture();
  expect(value(state, 0, 0)).toEqual({kind: "number", value: 4});
  expect(value(state, 0, 1)).toEqual({kind: "number", value: 8});
  expect(readStoredCell(state.document.sheets["sheet-1"].cells, 0, 3).present).toBe(false);
  const changed = derive(ownData({...state, calculation: {...state.calculation, pivots: {pivot: pivot(7)}}}));
  expect(value(changed, 0, 1)).toEqual({kind: "number", value: 16});
  const removed = derive(ownData({...changed, document: {...changed.document, pivotTables: {}}, calculation: {...changed.calculation, pivots: {}}}));
  expect(value(removed, 0, 1)).toEqual({kind: "number", value: 2});
  expect(value(original, 0, 0)).toEqual({kind: "number", value: 1});
  expect(value(state, 0, 1)).toEqual({kind: "number", value: 8});
  expect(derive(state).calculation.generated["sheet-1"]).toBe(state.calculation.generated["sheet-1"]);
});

it("protects blank generated positions from commands and array spills", async () => {
  const {state} = await fixture();
  const blocked = prepareWorkbookCommand({revision: 1, state}, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 4, input: "9"}]}, registry);
  expect(blocked).toMatchObject({status: "rejected", code: "pivotResultCell"});
  const spilled = prepareWorkbookCommand({revision: 1, state}, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "={1,2,3}"}]}, registry);
  if (spilled.status !== "prepared") throw new Error("Expected preparation");
  const next = ownData(spilled.state);
  expect(value(next, 1, 1)).toMatchObject({kind: "error", type: "#SPILL!"});
  const removed = derive(ownData({...next, document: {...next.document, pivotTables: {}}, calculation: {...next.calculation, pivots: {}}}));
  expect(value(removed, 1, 3)).toEqual({kind: "number", value: 3});
});

it("rejects malformed and overlapping layouts before creating a projection", () => {
  const first = {id: "pivot", sheetId: "sheet", anchor: {row: 0, col: 0}, layout: pivot(3).layout};
  expect(() => preparePivotProjection([first, {...first, id: "other", anchor: {row: 1, col: 1}}], {}, budget())).toThrow("overlap");
  expect(() => preparePivotProjection([{...first, layout: {...first.layout, cells: [...first.layout.cells, ...first.layout.cells]}}], {}, budget())).toThrow("duplicate");
  expect(() => preparePivotProjection([{...first, layout: {...first.layout, width: 0}}], {}, budget())).toThrow("Empty Pivot");
});

it("publishes metadata-only Pivot projection edits, removal and exact retained history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, error => {throw error;});
  const sheetId = "sheet-1", coord = {row: 1, col: 4};
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Sum", sheetId, anchor: {row: 0, col: 3},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {...definition, measures: [{...definition.measures[0], displayFormat: "0"}]},
    })).status).toBe("committed");
    const before = runtime.snapshot(), beforeDocument = before.document();
    expect(before.cell(sheetId, coord)?.value).toEqual({kind: "number", value: 12});
    expect(before.cell(sheetId, coord)?.format?.displayFormat).toBe("0");
    const edited = await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1",
      definition: {...definition, measures: [{...definition.measures[0], displayFormat: "0.00"}]},
    }]});
    expect(edited.status).toBe("committed");
    if (edited.status !== "committed") throw Error("Expected measure format edit");
    expect(runtime.snapshot().cell(sheetId, coord)?.value).toEqual({kind: "number", value: 12});
    expect(runtime.snapshot().cell(sheetId, coord)?.format?.displayFormat).toBe("0.00");
    const after = runtime.snapshot().document();
    expect(before.document()).toEqual(beforeDocument);
    await runtime.restore(edited.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(beforeDocument);
    await runtime.restore(edited.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}
    expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, coord)?.value).toEqual({kind: "number", value: 12});
    expect(runtime.snapshot().cell(sheetId, coord)?.format?.displayFormat).toBeUndefined();
    expect(before.cell(sheetId, coord)?.format?.displayFormat).toBe("0");
  } finally {runtime.dispose();}
});

it("builds refresh dependencies from actual candidate value reads, excluding authored-input reads", async () => {
  const {state} = await fixture();
  const functions = createFormulaEnvironment([reference]);
  const write = (input: string) => {
    const result = prepareWorkbookCommand({revision: 1, state}, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input}]}, functions);
    if (result.status !== "prepared") throw new Error("Expected source formula preparation");
    return ownData(result.state);
  };
  const cyclic = write("=D1");
  expect(prepareCandidatePivotOrder(cyclic, ["pivot"], budget())).toMatchObject({status: "rejected", cycle: ["pivot", "pivot"]});
  expect(prepareCandidatePivotOrder(cyclic, [], budget())).toMatchObject({status: "prepared", order: []});
  const inputOnly = write("=FORMULATEXT(D1)");
  expect(prepareCandidatePivotOrder(inputOnly, ["pivot"], budget())).toMatchObject({status: "prepared", order: ["pivot"]});
});

it("uses table body semantics when deriving refresh dependencies", async () => {
  const {state} = await fixture();
  const table = {id: "table", name: "Table", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}},
    hasHeaders: true, showTotals: true, columns: [{id: "value", name: "Value", index: 0}]};
  const candidate = ownData({...state, document: {...state.document, tables: {table}, pivotSources: {
    source: {id: "source", kind: "table" as const, revision: 1, tableId: "table", refreshPolicy: "manual" as const},
  }}});
  expect(prepareCandidatePivotOrder(candidate, ["pivot"], budget())).toMatchObject({status: "prepared"});
  const headerless = ownData({...candidate, document: {...candidate.document, tables: {table: {...table, hasHeaders: false}}}});
  expect(prepareCandidatePivotOrder(headerless, ["pivot"], budget())).toMatchObject({status: "rejected", cycle: ["pivot", "pivot"]});
});
