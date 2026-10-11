import {ErrorType} from "@msheet/core/errors";
import { expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { inaccessibleFormulaResult } from "./helpers/inaccessible-formula-result";
import type { WorkbookCommand } from "../commands";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";

it("publishes an ordered command batch once and restores it as one exact history entry", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const before = runtime.read();
  const listener = vi.fn();
  runtime.subscribe(listener);
  const result = await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=Source!A1+1" }] },
    { kind: "sheet.create", name: "Source" },
    { kind: "sheet.rename", sheetId: "sheet-2", name: "Data" },
    { kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "8" }] },
  ] });
  expect(result.status).toBe("committed");
  expect(listener).toHaveBeenCalledTimes(1);
  expect(runtime.read().revision).toBe(before.revision + 1);
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], 0, 0);
  expect(cell.present && cell.value.value).toEqual({ kind: "number", value: 9 });
  const after = runtime.read();
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.read().state).toBe(after.state);
});

it("discards all prior steps when a later command rejects", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const before = runtime.read();
  const listener = vi.fn();
  runtime.subscribe(listener);
  expect(await runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "sheet.create", name: "Data" },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "7" }] },
    { kind: "sheet.rename", sheetId: "sheet-2", name: "Sheet1" },
  ] })).toMatchObject({ status: "rejected", code: "duplicateSheetName" });
  expect(runtime.read()).toBe(before);
  expect(listener).not.toHaveBeenCalled();
  await runtime.execute({ kind: "sheet.create", name: "Data" });
  expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
});

it("uses intermediate spill semantics when applying later direct writes", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  try {
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1,2}"}]},
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "3"}]},
    ]});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected spill blocker batch");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: ErrorType.SPILL});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})).toMatchObject({input: "3", value: {kind: "number", value: 3}});
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("keeps empty and ineffective batches unchanged and rejects nesting", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect((await runtime.execute({ kind: "workbook.batch", commands: [] })).status).toBe("unchanged");
  expect((await runtime.execute({ kind: "workbook.batch", commands: [{ kind: "sheet.rename", sheetId: "sheet-1", name: "Sheet1" }] })).status).toBe("unchanged");
  expect(await runtime.execute({ kind: "workbook.batch", commands: [{ kind: "workbook.batch", commands: [] }] } as unknown as WorkbookCommand))
    .toMatchObject({ status: "rejected", code: "invalidBatch" });
});

it("discards a batch on an unexpected calculation exception and continues its queue", async () => {
  const runtime = new WorkbookRuntime({ formulaFunctionPacks: [{ functions: [{
    id: "broken", canonicalName: "BROKEN", category: "test",
    impl: inaccessibleFormulaResult,
  }] }] }, () => {});
  const before = runtime.read();
  await expect(runtime.execute({ kind: "workbook.batch", commands: [
    { kind: "sheet.create", name: "Data" },
    { kind: "cells.write", sheetId: "sheet-2", writes: [{ row: 0, col: 0, input: "=BROKEN()" }] },
  ] })).rejects.toThrow("Host result unavailable");
  expect(runtime.read()).toBe(before);
  expect((await runtime.execute({ kind: "sheet.create", name: "Later" })).status).toBe("committed");
});

it("queues observer commands after the entire batch and captures the submitted list", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  let submitted: ReturnType<WorkbookRuntime["execute"]> | undefined;
  const seen: number[] = [];
  runtime.subscribe(commit => {
    seen.push(commit.after.revision);
    if (seen.length === 1) submitted = runtime.execute({ kind: "sheet.rename", sheetId: "sheet-2", name: "Observer" });
  });
  const commands: Extract<WorkbookCommand, {kind: "workbook.batch"}>["commands"][number][] = [{ kind: "sheet.create", name: "Data" }];
  const pending = runtime.execute({ kind: "workbook.batch", commands });
  commands.length = 0;
  await pending;
  await submitted;
  expect(seen).toHaveLength(2);
  expect(seen[1]).toBe(seen[0] + 1);
  expect(runtime.read().state.document.sheets["sheet-2"].name).toBe("Observer");
});

it.each([
  [{ maxCellReads: 1 }, 5, [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=B1+1" }] },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 1, input: "4" }] },
  ]],
  [{ maxDependencyEdges: 1 }, 6, [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=B1+1" }, { row: 0, col: 1, input: "=4" }] },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 1, input: "=5" }] },
  ]],
  [{ maxFormulaEvaluations: 1 }, 5, [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "=B1+1" }] },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 1, input: "4" }] },
  ]],
  [{ maxMaterializedCells: 13 }, 5, [
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "={1,2}+C1" }] },
    { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 2, input: "4" }] },
  ]],
] as const)("does not meter formula work across batch members: %j", async (calculationLimits, expected, commands) => {
  const runtime = new WorkbookRuntime({ calculationLimits }, () => {});
  expect(await runtime.execute({ kind: "workbook.batch", commands })).toMatchObject({ status: "committed" });
  expect(runtime.snapshot().cell("sheet-1", { row: 0, col: 0 })?.value).toEqual({ kind: "number", value: expected });
});

// Command-level resource: each write's validation step charges the cumulative maxMaterializedCells of the command.
it("enforces cumulative command resources across members for non-formula work", async () => {
  const calculationLimits = { maxMaterializedCells: 2 };
  const commands = [0, 2, 4].map(row => ({ kind: "cells.write" as const, sheetId: "sheet-1",
    writes: [{ row, col: 0, input: "1" }, { row: row + 1, col: 0, input: "2" }] }));
  const runtime = new WorkbookRuntime({ calculationLimits }, () => {});
  const before = runtime.read();
  const listener = vi.fn();
  runtime.subscribe(listener);
  expect(await runtime.execute({ kind: "workbook.batch", commands })).toMatchObject({ status: "rejected", code: "calculationLimit" });
  expect(runtime.read()).toBe(before);
  expect(listener).not.toHaveBeenCalled();
  // Each member individually fits; a new command gets a new allowance.
  for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
});

