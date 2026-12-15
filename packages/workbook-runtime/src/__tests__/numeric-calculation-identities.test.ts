import {afterEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import {readStoredCell} from "../internal/cell-store";
import {strictReload} from "./helpers/strict-reload";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};
afterEach(() => {vi.restoreAllMocks(); vi.useRealTimers();});

it("preserves sparse range formula topology and scalar reads", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 1024, cols: 3}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=SUM(B1:B1024)+C1"}, {row: 0, col: 1, input: "=7"},
      {row: 1023, col: 1, input: "3"}, {row: 0, col: 2, input: "5"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 15});
    const trace = readStoredCell(runtime.read().state.calculation.dependencies["sheet-1"], 0, 0);
    expect(trace.present && trace.value.values).toEqual([
      {sheet: "SHEET1", top: 0, bottom: 1023, left: 1, right: 1},
      {sheet: "SHEET1", top: 0, bottom: 0, left: 2, right: 2},
    ]);
    expect((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "=A1"}]})).status).toBe("committed");
    for (const col of [0, 1]) expect(runtime.snapshot().cell("sheet-1", {row: 0, col})?.value).toEqual({kind: "error", type: "#CYCLE!"});
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("publishes identical documents, dynamic read changes and spill/cycle outcomes across reversed identity discovery", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(1700000000000);
  vi.spyOn(Math, "random").mockReturnValue(0.25);
  const first = new WorkbookRuntime({...options, rows: 20, cols: 10}, onError), second = new WorkbookRuntime({...options, rows: 20, cols: 10}, onError);
  const runtimes = [first, second];
  const writes = [
    {row: 0, col: 0, input: "=SUM(Data!A1:A2)"}, {row: 0, col: 1, input: "=IF(D1,E1,F1)"},
    {row: 0, col: 3, input: "1"}, {row: 0, col: 4, input: "5"}, {row: 0, col: 5, input: "5"},
    {row: 2, col: 0, input: "={1,2,3}"}, {row: 1, col: 1, input: "={4;5;6}"},
    {row: 5, col: 0, input: "=B6+1"}, {row: 5, col: 1, input: "=A6+1"},
    {row: 5, col: 2, input: "=D6"}, {row: 5, col: 3, input: "=C6"},
  ];
  try {
    for (const runtime of runtimes) {
      expect((await runtime.execute({kind: "sheet.create", name: "Data"})).status).toBe("committed");
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "7"}, {row: 1, col: 0, input: "3"}]})).status).toBe("committed");
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: runtime === first ? writes : [...writes].reverse()})).status).toBe("committed");
    }
    expect(first.snapshot().document()).toEqual(second.snapshot().document());
    for (const runtime of runtimes) {
      const retained = runtime.snapshot(), before = retained.document();
      const recalc = await runtime.execute({kind: "workbook.recalculate", mode: "all"});
      expect(recalc.status).toBe("committed"); if (recalc.status !== "committed") throw Error("Expected full calculation");
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 10});
      expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
      expect(runtime.snapshot().cell("sheet-1", {row: 2, col: 0})?.value).toEqual({kind: "error", type: "#SPILL!"});
      for (const col of [0, 1, 2, 3]) expect(runtime.snapshot().cell("sheet-1", {row: 5, col})?.value).toEqual({kind: "error", type: "#CYCLE!"});
      const after = runtime.snapshot().document();
      expect((await runtime.restore(recalc.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(recalc.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
      expect(retained.document()).toEqual(before);
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "0"}]})).status).toBe("committed");
      const state = runtime.read().state, trace = readStoredCell(state.calculation.dependencies["sheet-1"], 0, 1);
      expect(trace.present && trace.value.values).toEqual([
        {sheet: "SHEET1", top: 0, bottom: 0, left: 3, right: 3}, {sheet: "SHEET1", top: 0, bottom: 0, left: 5, right: 5},
      ]);
      vi.setSystemTime(1700000001000);
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 4, input: "99"}]})).status).toBe("committed");
      expect(readStoredCell(runtime.read().state.calculation.formulaEvaluations["sheet-1"], 0, 1)).toEqual(readStoredCell(state.calculation.formulaEvaluations["sheet-1"], 0, 1));
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 5, input: "8"}]})).status).toBe("committed");
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 8});
      strictReload(runtime, options); vi.setSystemTime(1700000000000);
    }
    expect(first.snapshot().document()).toEqual(second.snapshot().document());
  } finally {for (const runtime of runtimes) runtime.dispose();}
});

it("rejects edge-budget exhaustion and cancellation without publishing", async () => {
  const limited = new WorkbookRuntime({...options, calculationLimits: {maxDependencyEdges: 2}}, onError);
  try {
    const before = limited.snapshot();
    expect(await limited.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=SUM(B1:B3)"}, {row: 0, col: 1, input: "=1"}, {row: 1, col: 1, input: "=2"}, {row: 2, col: 1, input: "=3"},
    ]})).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(limited.snapshot()).toBe(before);
  } finally {limited.dispose();}
  const source = new WorkbookRuntime({...options, rows: 500, cols: 1}, onError);
  let resume: (() => void) | undefined;
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 400}, (_, row) => ({row, col: 0, input: "=1"}))})).status).toBe("committed");
    const loaded = loadWorkbookRuntime(source.snapshot().document(), {...options, preparationScheduler: () => new Promise<void>(resolve => {resume = resolve;})}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const before = loaded.runtime.snapshot(), ticket = loaded.runtime.submit({kind: "workbook.recalculate", mode: "all"});
      await vi.waitFor(() => expect(resume).toBeDefined());
      expect(ticket.cancel()).toBe(true); expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
      expect(loaded.runtime.snapshot()).toBe(before);
      resume!(); await Promise.resolve(); expect(loaded.runtime.snapshot()).toBe(before);
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("keeps distant coordinates and cross-sheet spill aliases distinct through full calculation, replacement and exact history", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 2 ** 19 + 8, cols: 2 ** 13 + 8}, onError);
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Data"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
      {row: 0, col: 0, input: "={20,30}"}, {row: 2 ** 19, col: 0, input: "=17"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=A524289+Data!A524289"}, {row: 0, col: 1, input: "=Data!B1"},
      {row: 2 ** 19, col: 0, input: "=13"}, {row: 0, col: 2 ** 13, input: "=11"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status).toBe("committed");
    for (const [row, col, value] of [[0, 0, 30], [0, 1, 30], [2 ** 19, 0, 13], [0, 2 ** 13, 11]])
      expect(runtime.snapshot().cell("sheet-1", {row, col})?.value).toEqual({kind: "number", value});
    strictReload(runtime, options);
    const retained = runtime.snapshot(), before = retained.document();
    const changed = await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "9"}]});
    expect(changed.status).toBe("committed"); if (changed.status !== "committed") throw Error("Expected replacement");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 1})).toBeUndefined();
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0});
    const after = runtime.snapshot().document();
    expect((await runtime.restore(changed.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(changed.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    expect(retained.document()).toEqual(before); strictReload(runtime, options);
  } finally {runtime.dispose();}
});
