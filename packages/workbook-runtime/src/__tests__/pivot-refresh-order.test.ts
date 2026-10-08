import {storeDomainData} from "../model/domain-data";
import {expect, it} from "vitest";
import {normalizePivotDefinition} from "@msheet/pivot";
import {createEmptyWorkbook} from "../model/create-workbook";
import {ownData} from "../internal/owned-data";
import {CellEditor} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {orderPivotRefreshIds} from "../features/pivot-refresh-order";
import {prepareCandidatePivotOrder} from "../prepare-pivot-order";
import {preparePivotRefreshAttempts} from "../prepare-pivot-refresh";
import {preparePivotDependencyOrder} from "../features/pivot-dependencies";
const budget = () => createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
function fixture() {
  const empty = createEmptyWorkbook({rows: 20, cols: 10}), sheet = empty.document.sheets["sheet-1"];
  const definition = storeDomainData(normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}));
  const report = (id: string, sheetId: string, row: number, col: number) => ({id, name: id, sourceId: "source-1", sheetId, anchor: {row, col}, definition});
  const cells = new CellEditor<AuthoredCell>(null);
  ["Region", "Product", "Sales"].forEach((value, col) => cells.set(0, col, {content: {kind: "literal", input: value, value}}));
  cells.set(1, 0, {content: {kind: "literal", input: "North", value: "North"}});
  return ownData({...empty, document: {...empty.document, sheetOrder: ["sheet-b", "sheet-a"],
    sheets: {"sheet-a": {...sheet, id: "sheet-a", name: "A", cells: cells.finish().cells}, "sheet-b": {...sheet, id: "sheet-b", name: "B"}},
    pivotSources: {"source-1": {kind: "range" as const, id: "source-1", sheetId: "sheet-a", revision: 1,
      refreshPolicy: "onSourceChange" as const, fieldIds: ["region", "product", "sales"], range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}}},
    pivotTables: {last: report("last", "sheet-a", 5, 1), first: report("first", "sheet-b", 8, 2), second: report("second", "sheet-b", 8, 4)},
  }});
}
it("orders the original reports by sheet and anchor in both planning and actual computation", () => {
  const state = fixture(), requested = ["last", "second", "first"];
  expect(orderPivotRefreshIds(state.document.pivotTables, state.document.sheetOrder, requested, budget())).toEqual(["first", "second", "last"]);
  expect(prepareCandidatePivotOrder(state, requested, budget())).toMatchObject({status: "prepared", order: ["first", "second", "last"]});
  const attempts = preparePivotRefreshAttempts(state, requested, budget());
  expect(attempts.status).toBe("captured");
  if (attempts.status === "captured") expect(Object.keys(attempts.results)).toEqual(["first", "second", "last"]);
  expect(requested).toEqual(["last", "second", "first"]);
});
it("uses identity only after sheet, row and column and responds to sheet reordering", () => {
  const state = fixture(), reports = state.document.pivotTables;
  expect(orderPivotRefreshIds(reports, ["sheet-a", "sheet-b"], ["second", "first", "last", "first"], budget())).toEqual(["last", "first", "second"]);
  const sameAnchor = {...reports, z: {...reports.first, id: "z"}, a: {...reports.first, id: "a"}};
  expect(orderPivotRefreshIds(sameAnchor, state.document.sheetOrder, ["z", "a"], budget())).toEqual(["a", "z"]);
});
it("keeps upstream dependencies ahead of higher-priority consumers", () => {
  const range = (row: number) => ({sheet: "A", top: row, bottom: row, left: 0, right: 0});
  expect(preparePivotDependencyOrder({budget: budget(), formulas: [], pivots: [
    {id: "consumer", priority: 0, source: range(10), output: range(20)},
    {id: "upstream", priority: 1, source: range(0), output: range(10)},
  ]})).toMatchObject({status: "prepared", order: ["upstream", "consumer"]});
});

async function liveFixture() {
  const {WorkbookRuntime} = await import("../WorkbookRuntime");
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  const definition = storeDomainData(normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}));
  const commit = async (command: import("../commands").WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  await commit({kind: "sheet.create", name: "B"});
  await commit({kind: "sheet.reorder", sheetIds: ["sheet-2", "sheet-1"]});
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: ["Region", "Product", "Sales"].map((input, col) => ({row: 0, col, input}))});
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "North"}]});
  await commit({kind: "pivot.create", name: "last", sheetId: "sheet-1", anchor: {row: 5, col: 1}, definition,
    source: {kind: "range", sheetId: "sheet-1", fieldIds: ["region", "product", "sales"], refreshPolicy: "onSourceChange",
      range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}}});
  const sourceId = runtime.snapshot().pivotReports()[0].sourceId;
  for (const [name, col] of [["first", 2], ["second", 4]] as const)
    await commit({kind: "pivot.create", name, sheetId: "sheet-2", anchor: {row: 8, col}, definition, source: {kind: "existing", sourceId}});
  return {runtime, sourceId, commit};
}
it("refreshes automatic range sources for the original inside edit but ignores the outside coordinate", async () => {
  const {runtime, sourceId, commit} = await liveFixture(), before = runtime.snapshot().document();
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 1, input: "Changed"}]});
  const inside = runtime.snapshot().document();
  expect(inside.pivotSources[sourceId].revision).toBe(before.pivotSources[sourceId].revision + 1);
  for (const id of Object.keys(inside.pivotTables)) {
    const result = inside.results.pivots[id];
    expect(result.sourceRevision).toBe(inside.pivotSources[sourceId].revision);
    const row = result.sourceSnapshot.sourceRows.indexOf(3);
    expect(result.sourceSnapshot.records[row].product).toBe("Changed");
  }
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 10, input: "Outside"}]});
  const outside = runtime.snapshot().document();
  expect(outside.pivotSources[sourceId]).toEqual(inside.pivotSources[sourceId]);
  expect(outside.results.pivots).toEqual(inside.results.pivots);
});
it("skips unchanged source values and publishes a changed shared source and all reports atomically", async () => {
  const {runtime, sourceId} = await liveFixture(), before = runtime.snapshot();
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "North"}]})).toMatchObject({status: "unchanged"});
  expect(runtime.snapshot()).toBe(before);
  const {prepareAutomaticPivotRefresh} = await import("../prepare-automatic-pivot-refresh");
  const {createFormulaEnvironment} = await import("../formula-environment");
  const original = runtime.read().state;
  const candidate = ownData({...original, calculation: {...original.calculation, pivots: {...original.calculation.pivots}}});
  const unchanged = prepareAutomaticPivotRefresh(original, candidate, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS, new Date(0), budget());
  expect(unchanged.status).toBe("prepared");
  if (unchanged.status === "prepared") {
    expect(unchanged.state).toBe(candidate);
    expect(unchanged.state.document.pivotSources[sourceId].revision).toBe(1);
    for (const id of Object.keys(original.calculation.pivots)) expect(unchanged.state.calculation.pivots[id]).toBe(original.calculation.pivots[id]);
  }
  const publications: import("../index").WorkbookSnapshot[] = [];
  const unsubscribe = runtime.subscribe(commit => publications.push(commit.after));
  const changed = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "South"}]});
  expect(changed.status).toBe("committed"); expect(publications).toHaveLength(1);
  const document = publications[0].document();
  expect(document.pivotSources[sourceId].revision).toBe(2);
  for (const id of Object.keys(document.pivotTables)) {
    expect(document.results.pivots[id].sourceRevision).toBe(2);
    expect(document.results.pivots[id].sourceSnapshot.records[0].region).toBe("South");
    expect(before.document().results.pivots[id].sourceSnapshot.records[0].region).toBe("North");
  }
  unsubscribe();
});
