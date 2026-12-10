import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookDocument } from "../prepare-workbook-document";
import { prepareWorkbookCommand } from "../prepare-command";
import { exportWorkbookDocument } from "../export-workbook-document";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { CommandCoordinator } from "../internal/command-coordinator";
import type { WorkbookState } from "../model/workbook";
import type { WorkbookCommand } from "../commands";

const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS), limits = resolveCalculationLimits();
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 30, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 10, col: 0, input: "=SUM(A2:A3)"}, {row: 11, col: 0, input: "=RAND()"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  await runtime.execute({kind: "name.setPivotResult", name: "SummaryValues", pivotId: "pivot-1"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "19"}]});
  return runtime;
}

it("prepares a complete owned document and continues commands with local publication and history", async () => {
  const runtime = await fixture(), original = runtime.read();
  const input = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const result = prepareWorkbookDocument(input, registry, limits);
  if (result.status !== "prepared") throw new Error(`Unexpected ${result.status}`);
  expect(exportWorkbookDocument(result.state, createCalculationBudget(limits))).toEqual(runtime.snapshot().document());
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(result.state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  const command = await coordinator.execute({kind: "sheet.create", name: "Next"});
  expect(command.status).toBe("committed"); expect(publications).toBe(1);
  expect(coordinator.read().state.document.sheets["sheet-2"].name).toBe("Next");
  if (command.status !== "committed") throw new Error("Expected commit");
  await coordinator.restore(command.commit.history, "undo"); expect(coordinator.read().state).toBe(result.state);
  await coordinator.restore(command.commit.history, "redo");
  input.sheets["sheet-1"].name = "Changed";
  expect(result.state.document.sheets["sheet-1"].name).toBe("Sheet1");
  expect(runtime.read()).toBe(original);
});

it("reserves identities referenced only by a validated historical manual source", async () => {
  const runtime = await fixture(), input = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  // The current source is newer than its retained capture, so historical sheet
  // identity can remain after that sheet was removed from the authored catalog.
  const snapshot = input.results.pivots["pivot-1"].sourceSnapshot;
  snapshot.sheetId = "sheet-80"; snapshot.source.sheetId = "sheet-80";
  const result = prepareWorkbookDocument(input, registry, limits);
  if (result.status !== "prepared") throw new Error(`Unexpected ${JSON.stringify(result)}`);
  expect(result.state.identities.nextSheet).toBe(81);
  const next = prepareWorkbookCommand({revision: 0, state: result.state}, {kind: "sheet.create", name: "New"}, registry, limits);
  if (next.status !== "prepared") throw new Error(`Unexpected ${next.status}`);
  expect(next.state.document.sheets["sheet-81"].name).toBe("New");
});

it("rejects incomplete data, accessors and late result corruption without changing the source runtime", async () => {
  const runtime = await fixture(), before = runtime.read();
  for (const mutate of [
    (input: any) => {delete input.results;},
    (input: any) => {delete input.sheets;},
    (input: any) => {input.registry = {};},
    (input: any) => {input.results.filteredRows = {"sheet-1": {1: true}};},
    (input: any) => {input.results.cells["sheet-1"].find((cell: any) => cell.row === 10 && cell.col === 0).data.value.value = 999;},
  ]) {
    const input = JSON.parse(JSON.stringify(runtime.snapshot().document())); mutate(input);
    expect(prepareWorkbookDocument(input, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
  const input = {...runtime.snapshot().document()}, getter = vi.fn(); Object.defineProperty(input, "results", {get: getter});
  expect(prepareWorkbookDocument(input, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(getter).not.toHaveBeenCalled(); expect(runtime.read()).toBe(before);
});

it("applies host limits to the complete loading path and handles a blank workbook", async () => {
  const runtime = await fixture();
  for (const options of [{maxCellReads: 1}, {maxMaterializedCells: 1}]) {
    expect(prepareWorkbookDocument(runtime.snapshot().document(), registry, resolveCalculationLimits(options))).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
  const blank = new WorkbookRuntime({}, () => {});
  expect(prepareWorkbookDocument(blank.snapshot().document(), registry, limits).status).toBe("prepared");
});
