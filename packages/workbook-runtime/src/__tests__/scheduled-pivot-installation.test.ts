import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as reference} from "@msheet/formula-pack-reference";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("cancels scheduled formula installation after Pivot computation without publishing either result", async () => {
  const options = {rows: 500, cols: 12, formulaFunctionPacks: [reference]};
  const source = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1";
  await source.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Sales"}, {row: 1, col: 0, input: "10"}, {row: 2, col: 0, input: "20"},
  ]});
  expect((await source.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  await source.execute({kind: "cells.write", sheetId, writes: Array.from({length: 400}, (_, row) => ({
    row: row + 10, col: 0, input: '=GETPIVOTDATA("Total Sales",$E$1)',
  }))});
  await source.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "15"}]});
  expect(source.snapshot().cell(sheetId, {row: 409, col: 0})?.value).toEqual({kind: "number", value: 30});
  const events: string[] = [];
  let hold = true;
  const pivotComputationExecutor: PivotComputationExecutor = {execute(input, limits) {
    events.push("pivot");
    return synchronousPivotComputationExecutor.execute(input, limits);
  }};
  const loaded = loadWorkbookRuntime(source.snapshot().document(), {...options, pivotComputationExecutor,
    preparationScheduler: () => {events.push("pause"); return hold ? new Promise<void>(() => {}) : Promise.resolve();},
  }, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot();
  let publications = 0;
  runtime.subscribe(() => publications++);
  const ticket = runtime.submit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(events).toContain("pause"));
  expect(events.slice(0, 2)).toEqual(["pivot", "pause"]);
  expect(runtime.snapshot()).toBe(before);
  expect(ticket.cancel()).toBe(true);
  expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
  expect(publications).toBe(0);
  expect(runtime.snapshot()).toBe(before);
  hold = false;
  const refreshed = await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(refreshed.status).toBe("committed");
  expect(publications).toBe(1);
  for (let row = 10; row < 410; row++) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual({kind: "number", value: 35});
  if (refreshed.status !== "committed") throw new Error("Expected refresh");
  const after = runtime.snapshot().document();
  await runtime.restore(refreshed.commit.history, "undo");
  expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(refreshed.commit.history, "redo");
  expect(runtime.snapshot().document()).toEqual(after);
  runtime.dispose();
});
