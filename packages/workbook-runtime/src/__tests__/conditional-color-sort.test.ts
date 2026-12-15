import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";
import type { AuthoredCell, WorkbookState } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { CommandCoordinator } from "../internal/command-coordinator";
import { readStoredCell } from "../internal/cell-store";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareWorkbookCommand } from "../prepare-command";
import { resolveCalculationLimits } from "../model/calculation-limits";

const range = {start: {row: 0, col: 0}, end: {row: 4, col: 0}};
const registry = createFormulaEnvironment([]);
async function fixture(table: boolean, formula = "=A2>5") {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Value", "1", "9", "2", "8"].map((input, row) => ({row, col: 0, input}))});
  if (table) await runtime.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  const initial = runtime.read().state;
  return ownData({...initial, document: {...initial.document, sheets: {...initial.document.sheets,
    "sheet-1": {...initial.document.sheets["sheet-1"], conditionalFormats: [{
      id: "color", priority: 0, ranges: [{start: {row: 1, col: 0}, end: {row: 4, col: 0}}],
      condition: {type: "formula" as const, formula}, format: {bgColor: "#0000ff"},
    }]},
  }}});
}

it.each([false, true])("captures conditional color sort keys before permuting rows (table=%s)", async table => {
  const initial = await fixture(table);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, command) => prepareWorkbookCommand(base, command, registry), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  const keys = [{kind: "color" as const, col: 0, target: "bgColor" as const, color: "#0000ff"}];
  const command: WorkbookCommand = table ? {kind: "table.sort", tableId: "table-1", keys}
    : {kind: "range.sort", sheetId: "sheet-1", range, hasHeaders: true, keys};
  const result = await coordinator.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  const sorted = coordinator.read().state;
  const inputs = [1, 2, 3, 4].map(row => {
    const cell = readStoredCell<AuthoredCell>(sorted.document.sheets["sheet-1"].cells, row, 0);
    return cell.present && cell.value.content?.kind === "literal" ? cell.value.content.input : undefined;
  });
  expect(inputs).toEqual(["9", "8", "1", "2"]);
  expect(publications).toBe(1);
  expect((await coordinator.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(initial);
  expect((await coordinator.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(sorted);
});

it("discards color sort preparation on conditional resource failure and permits a value sort", async () => {
  // Target CF evaluation, independently of the row-visibility scan's command work.
  const initial = await fixture(false, "=A2>{5,6}");
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, command) => prepareWorkbookCommand(base, command, registry, resolveCalculationLimits({maxArrayCells: 1})), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  const base = {kind: "range.sort" as const, sheetId: "sheet-1", range, hasHeaders: true};
  expect(await coordinator.execute({...base, keys: [{kind: "color", col: 0, target: "bgColor", color: "#0000ff"}]}))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(coordinator.read().state).toBe(initial);
  expect(publications).toBe(0);
  expect((await coordinator.execute({...base, keys: [{kind: "value", col: 0, order: "asc"}]})).status).toBe("committed");
  expect(publications).toBe(1);
  expect([1, 2, 3, 4].map(row => readStoredCell<AuthoredCell>(coordinator.read().state.document.sheets["sheet-1"].cells, row, 0)))
    .toMatchObject([{value: {content: {input: "1"}}}, {value: {content: {input: "2"}}}, {value: {content: {input: "8"}}}, {value: {content: {input: "9"}}}]);
});
