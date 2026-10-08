import { loadWorkbookRuntime } from "../index";
import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import { createEvaluationRandom } from "../internal/evaluation-random";

it("captures entropy once per command and separates formula streams from traversal order", async () => {
  const ambient = vi.spyOn(Math, "random").mockReturnValue(0.42);
  try {
    const first = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    const second = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    const writes = [{row: 0, col: 0, input: "=RAND()+RAND()"}, {row: 1, col: 0, input: "=RANDARRAY(1,2)"},
      {row: 2, col: 0, input: "=RANDBETWEEN(1,100)"}];
    const edit = await first.execute({kind: "cells.write", sheetId: "sheet-1", writes});
    expect(edit.status).toBe("committed");
    if (edit.status !== "committed") throw new Error("Expected commit");
    expect(ambient).toHaveBeenCalledTimes(1);
    expect((await second.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...writes].reverse()})).status).toBe("committed");
    expect(ambient).toHaveBeenCalledTimes(2);
    const range = {start: {row: 0, col: 0}, end: {row: 2, col: 1}};
    expect(first.snapshot().cells("sheet-1", range)).toEqual(second.snapshot().cells("sheet-1", range));
    const retained = first.snapshot();
    ambient.mockReturnValue(0.75);
    const recalculated = await first.execute({kind: "workbook.recalculate", mode: "volatile"});
    expect(recalculated.status).toBe("committed");
    if (recalculated.status !== "committed") throw new Error("Expected recalculation");
    expect(ambient).toHaveBeenCalledTimes(3);
    expect(first.snapshot().cells("sheet-1", range)).not.toEqual(retained.cells("sheet-1", range));
    ambient.mockImplementation(() => {throw new Error("History must not recalculate");});
    expect((await first.restore(recalculated.commit.history, "undo")).status).toBe("committed");
    expect(first.snapshot().cells("sheet-1", range)).toEqual(retained.cells("sheet-1", range));
  } finally {ambient.mockRestore();}
});

it("does not publish captured evaluation inputs for unchanged or rejected commands", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), initial = runtime.read();
  expect((await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: true})).status).toBe("unchanged");
  expect(runtime.read()).toBe(initial);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]},
    {kind: "sheet.rename", sheetId: "missing", name: "Missing"},
  ]})).status).toBe("rejected");
  expect(runtime.read()).toBe(initial);
  expect(runtime.read().state.evaluation).toBe(initial.state.evaluation);
});

it("retains each formula's evaluation inputs across later metadata commits and history", async () => {
  const ambient = vi.spyOn(Math, "random").mockReturnValue(0.25);
  vi.useFakeTimers({toFake: ["Date"]});
  try {
    vi.setSystemTime(new Date("2025-01-01T00:00:00Z"));
    const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=NOW()"}]});
    const initial = runtime.read().state, captured = initial.evaluation;
    expect(readStoredCell(initial.calculation.formulaEvaluations["sheet-1"], 0, 0)).toMatchObject({value: captured});
    const random = createEvaluationRandom(captured.randomSeed, ["cell", "sheet-1", 0, 0])();
    expect(readStoredCell(initial.calculation.cells["sheet-1"], 0, 0)).toMatchObject({value: {value: {kind: "number", value: random}}});
    ambient.mockReturnValue(0.75); vi.setSystemTime(new Date("2026-01-01T00:00:00Z"));
    await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
    const metadata = runtime.read().state;
    expect(metadata.evaluation).not.toEqual(captured);
    expect(metadata.calculation.formulaEvaluations).toBe(initial.calculation.formulaEvaluations);
    expect(runtime.snapshot().document().results.formulaEvaluations["sheet-1"]).toEqual([
      {row: 0, col: 0, data: captured}, {row: 1, col: 0, data: captured},
    ]);
    const recalculated = await runtime.execute({kind: "workbook.recalculate", mode: "volatile"});
    if (recalculated.status !== "committed") throw new Error("Expected recalculation.");
    expect(readStoredCell(runtime.read().state.calculation.formulaEvaluations["sheet-1"], 0, 0)).toMatchObject({value: runtime.read().state.evaluation});
    await runtime.restore(recalculated.commit.history, "undo");
    expect(runtime.read().state.calculation.formulaEvaluations).toBe(metadata.calculation.formulaEvaluations);
    expect(runtime.read().state.calculation.cells).toBe(metadata.calculation.cells);
  } finally {ambient.mockRestore(); vi.useRealTimers();}
});

it("removes evaluation ownership when a formula or its sheet is removed", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]});
  expect(readStoredCell(runtime.read().state.calculation.formulaEvaluations["sheet-1"], 0, 0).present).toBe(true);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "3"}]});
  expect(readStoredCell(runtime.read().state.calculation.formulaEvaluations["sheet-1"], 0, 0).present).toBe(false);
  await runtime.execute({kind: "sheet.create", name: "Other"});
  expect((await runtime.execute({kind: "sheet.delete", sheetId: "sheet-1"})).status).toBe("committed");
  expect(runtime.read().state.calculation.formulaEvaluations).not.toHaveProperty("sheet-1");
});

it("refreshes exact stamps for unchanged arithmetic results while retaining unrelated formulas and replaying history", async () => {
  const runtime = new WorkbookRuntime({}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "=A1+1"},
      {row: 2, col: 0, input: "=A2+1"}, {row: 3, col: 0, input: "=7"},
    ]});
    const before = runtime.snapshot().document(), old = runtime.read().state.evaluation;
    const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "=(A1)+1"}]});
    if (result.status !== "committed") throw Error("Expected edit");
    const current = runtime.read().state;
    for (const row of [1, 2]) expect(readStoredCell(current.calculation.formulaEvaluations["sheet-1"], row, 0)).toMatchObject({value: current.evaluation});
    expect(readStoredCell(current.calculation.formulaEvaluations["sheet-1"], 3, 0)).toMatchObject({value: old});
    const after = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("replays scoped named formulas with the originating cell's captured time and entropy", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "name.setFormula", name: "Sample", sheetId: "sheet-1",
    scope: {kind: "worksheet", sheetId: "sheet-1"}, baseCell: {row: 0, col: 0}, refersTo: "=RAND()+NOW()"});
  await runtime.execute({kind: "name.setFormula", name: "Nested", sheetId: "sheet-1",
    scope: {kind: "worksheet", sheetId: "sheet-1"}, baseCell: {row: 0, col: 0}, refersTo: "=Sample"});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 3, col: 3, input: "=Sheet1!Nested"},
  ]})).status).toBe("committed");
  const before = runtime.snapshot().cell("sheet-2", {row: 3, col: 3});
  expect(before?.value).toMatchObject({kind: "number"});
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().cell("sheet-2", {row: 3, col: 3})).toEqual(before);
});
