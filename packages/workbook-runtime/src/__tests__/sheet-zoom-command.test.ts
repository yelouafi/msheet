import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
const zoom = (value: unknown): Extract<WorkbookCommand, {kind: "sheet.setZoom"}> => ({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: value} as Extract<WorkbookCommand, {kind: "sheet.setZoom"}>);

it("clamps and rounds finite zoom, removes 100, and publishes nothing for unchanged zoom", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    for (const [input, expected] of [[5, 10], [999, 400], [84.6, 85], [100, 100]]) {
      expect(await runtime.execute(zoom(input))).toMatchObject({status: "committed", commit: {historyTransparent: true, structure: []}});
      expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(expected);
    }
    expect(runtime.snapshot().revision).toBe(4);
    expect(runtime.snapshot().document().sheets["sheet-1"]).not.toHaveProperty("zoom");
    const before = runtime.snapshot();
    expect((await runtime.execute(zoom(100))).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({...zoom(80), sheetId: "missing"} as WorkbookCommand))).toMatchObject({status: "rejected", code: "missingSheet"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each(["80", null, undefined, NaN, Infinity, -Infinity, {}, []])("rejects invalid zoom %j without publication", async value => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute(zoom(value))).toMatchObject({status: "rejected", code: "invalidSheetCommand"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("rejects zoom in a batch atomically, including an unchanged zoom", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    for (const value of [80, 100]) {
      expect(await runtime.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "42"}]}, zoom(value),
      ]})).toMatchObject({status: "rejected", code: "invalidBatch"});
      expect(runtime.snapshot().revision).toBe(0);
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
      expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(100);
    }
  } finally {runtime.dispose();}
});
it("keeps public restore exact while history-aware restoration publishes an exempt-field refresh without a resolver", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    const edit = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "42"}]});
    const changed = await runtime.execute(zoom(80));
    if (edit.status !== "committed" || changed.status !== "committed") throw Error("Expected commits");
    const history = runtime.composeHistory([{change: edit.commit.history, direction: "redo"}, {change: changed.commit.history, direction: "redo"}]);
    if (!history) throw Error("Expected composed history");
    const restored = await runtime.restoreWithHistoryRefresh(history, "undo");
    expect(restored).toMatchObject({status: "committed", commit: {origin: {kind: "restore"}, historyRefresh: {}}});
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(80);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    if (restored.status !== "committed" || !restored.commit.historyRefresh) throw Error("Expected carry refresh");
    expect((await runtime.restore(restored.commit.historyRefresh, "undo")).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(100);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    expect((await runtime.restore(restored.commit.historyRefresh, "redo")).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(80);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    const refresh = await runtime.execute(zoom(90));
    if (refresh.status !== "committed") throw Error("Expected zoom commit");
    expect((await runtime.restore(refresh.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(80);
    expect((await runtime.restore(refresh.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(90);
  } finally {runtime.dispose();}
});

it.each(["cells.write", "cells.edit", "cells.editMany"] as const)("rebases %s revisions across zoom and retains stale guards after authored edits", async kind => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const command = (input: string): WorkbookCommand => kind === "cells.edit"
    ? {kind, sheetId: "sheet-1", row: 0, col: 0, input, expectedRevision: 0}
    : {kind, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}], expectedRevision: 0};
  try {
    await runtime.execute(zoom(80)); await runtime.execute(zoom(90));
    expect((await runtime.execute(command("42"))).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 42});
    const before = runtime.snapshot();
    expect(await runtime.execute(command("stale"))).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().revision).toBe(3);
  } finally {runtime.dispose();}
});

it("preserves volatile colours, colour-filter visibility, evaluation seed and RAND/NOW values on zoom", async () => {
  vi.stubEnv("TZ", "UTC"); vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2024-01-02T12:00:00Z"));
  const random = vi.spyOn(Math, "random").mockReturnValue(0.11);
  const runtime = createWorkbookRuntime({rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Amount"}, ...[1, 2, 3, 4].map(row => ({row, col: 0, input: String(row)})),
      {row: 0, col: 1, input: "=RAND()"}, {row: 0, col: 2, input: "=NOW()"},
    ]});
    await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 4, col: 0}}],
      condition: {type: "formula", formula: "=RAND()>0.5"}, format: {bgColor: "#ff0000"},
    }});
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1", filterId: "filter-1"},
      range: {start: {row: 0, col: 0}, end: {row: 4, col: 0}}, hasHeaders: true,
      criteria: {0: {type: "color", target: "bgColor", color: "#ff0000"}}});
    const before = runtime.snapshot();
    const colours = () => [1, 2, 3, 4].map(row => runtime.snapshot().format("sheet-1", {row, col: 0}).format?.bgColor);
    expect(colours()).toEqual([undefined, {hex: "#ff0000"}, {hex: "#ff0000"}, undefined]);
    expect(before.sheet("sheet-1").filteredRows).toEqual({1: true, 4: true});
    expect(before.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0.4280464125331491});
    expect(before.document().results.evaluation.randomSeed).toBe(472446402);
    expect(before.sheet("sheet-1").conditionalFormats).toHaveLength(1);
    expect(Object.keys(before.sheet("sheet-1").filters ?? {})).toHaveLength(1);
    random.mockReturnValue(0.77); vi.setSystemTime(new Date("2030-06-15T23:00:00Z"));
    expect((await runtime.execute(zoom(80))).status).toBe("committed");
    expect(runtime.snapshot().document().results.evaluation.randomSeed).toBe(472446402);
    expect(colours()).toEqual([undefined, {hex: "#ff0000"}, {hex: "#ff0000"}, undefined]);
    expect(runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({1: true, 4: true});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0.4280464125331491});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 45293.5});
    expect(runtime.snapshot().document().results).toEqual(before.document().results);
  } finally {runtime.dispose(); random.mockRestore(); vi.useRealTimers(); vi.unstubAllEnvs();}
});


it("does not evaluate an incrementing volatile function on zoom and retains spill dependencies", async () => {
  let ticks = 0;
  const counter = {functions: [{id: "tick", canonicalName: "TICK", category: "test", volatile: true,
    impl: () => ({kind: "number" as const, value: ++ticks})}]};
  const runtime = createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: [...FORMULA_FUNCTION_PACKS, counter]}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 7, col: 0, input: "2"},
      {row: 0, col: 2, input: "={1,2}+A8"}, {row: 0, col: 4, input: "=D1*2"},
    ]});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=TICK()"}]});
    expect(ticks).toBe(1);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1});
    expect((await runtime.execute(zoom(80))).status).toBe("committed");
    expect(ticks).toBe(1);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1});
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 7, col: 0, input: "3"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toEqual({kind: "number", value: 5});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 4})?.value).toEqual({kind: "number", value: 10});
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(80);
  } finally {runtime.dispose();}
});
