import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {strictReload} from "./helpers/strict-reload";

const options = {rows: 20, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  return result.commit;
}
function value(runtime: WorkbookRuntime, row: number, col: number, sheetId = "sheet-1") {
  return runtime.snapshot().cell(sheetId, {row, col})?.value ?? null;
}

it("fully recalculates cross-sheet chains, ranges, dynamic reads and conditional cycles with exact snapshots and history", async () => {
  const runtime = createWorkbookRuntime(options, onError);
  try {
    await commit(runtime, {kind: "sheet.create", name: "Data"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [
      {row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "=SUM(A1:A2)"},
    ]});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=Data!A3+1"}, {row: 0, col: 1, input: "=SUM(Data!A1:A3)"},
      {row: 0, col: 2, input: '=INDIRECT("Data!A3")*2'},
      {row: 0, col: 3, input: "=IF(E1,D1,7)"}, {row: 0, col: 4, input: "0"},
      {row: 0, col: 5, input: "=IF(E1,G1,8)"}, {row: 0, col: 6, input: "=F1+1"},
    ]});
    const before = runtime.snapshot(), document = before.document();
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    const recalculated = await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    unsubscribe();
    expect(publications).toBe(1);
    expect([0, 1, 2, 3, 5, 6].map(col => value(runtime, 0, col))).toEqual(
      [6, 10, 10, 7, 8, 9].map(value => ({kind: "number", value})));
    const after = runtime.snapshot().document();
    expect(after.results.cells).toEqual(document.results.cells);
    expect(after.results.formulaEvaluations["sheet-1"]).toHaveLength(6);
    expect(after.results.formulaEvaluations["sheet-2"]).toHaveLength(1);
    for (const entries of Object.values(after.results.formulaEvaluations)) for (const entry of entries)
      expect(entry.data).toEqual({time: after.results.evaluation.time, randomSeed: after.results.evaluation.randomSeed});
    expect(before.document()).toEqual(document);
    strictReload(runtime, options);
    expect((await runtime.restore(recalculated.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.restore(recalculated.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);

    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 4, input: "1"}]});
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    for (const col of [3, 5, 6]) expect(value(runtime, 0, col)).toEqual({kind: "error", type: "#CYCLE!"});
    strictReload(runtime, options);
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 4, input: "0"}]});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "5"}]});
    expect([0, 1, 2, 3, 5, 6].map(col => value(runtime, 0, col))).toEqual(
      [9, 16, 16, 7, 8, 9].map(value => ({kind: "number", value})));
    expect(before.document()).toEqual(document);
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("keeps volatile-only propagation and ordinary edits while full recalculation refreshes unrelated deterministic formulas", async () => {
  let steady = 10, ticks = 0;
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [{functions: [
    {id: "steady", canonicalName: "STEADY", category: "test", impl: () => ({kind: "number", value: steady})},
    {id: "tick", canonicalName: "TICK", category: "test", volatile: true, impl: () => ({kind: "number", value: ++ticks})},
  ]}]}, onError);
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=STEADY()"}, {row: 0, col: 1, input: "=TICK()"},
      {row: 0, col: 2, input: "=B1+1"}, {row: 0, col: 3, input: "=C1+1"},
      {row: 1, col: 0, input: "2"}, {row: 1, col: 1, input: "=A2+1"}, {row: 1, col: 2, input: "=B2+1"},
    ]});
    steady = 20;
    await commit(runtime, {kind: "workbook.recalculate", mode: "volatile"});
    expect([0, 1, 2, 3].map(col => value(runtime, 0, col))).toEqual(
      [10, 2, 3, 4].map(value => ({kind: "number", value})));
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]});
    expect([0, 1, 2].map(col => value(runtime, 1, col))).toEqual(
      [8, 9, 10].map(value => ({kind: "number", value})));
    expect([0, 1, 2, 3].map(col => value(runtime, 0, col))).toEqual(
      [10, 3, 4, 5].map(value => ({kind: "number", value})));
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect([0, 1, 2, 3].map(col => value(runtime, 0, col))).toEqual(
      [20, 4, 5, 6].map(value => ({kind: "number", value})));
  } finally {runtime.dispose();}
});

it("recalculates named-formula changes, retires disappearing spill children and retries colliding spills", async () => {
  const runtime = createWorkbookRuntime(options, onError);
  const shape = (refersTo: string): WorkbookCommand => ({kind: "name.setFormula", name: "Shape", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo});
  try {
    await commit(runtime, shape("={1,2,3}"));
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "=Shape"}]});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 1, input: "={4;5;6}"}, {row: 4, col: 0, input: "=C2"}, {row: 4, col: 1, input: "=B3"},
    ]});
    expect(value(runtime, 0, 1)).toEqual({kind: "error", type: "#SPILL!"});
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect(value(runtime, 0, 1)).toEqual({kind: "error", type: "#SPILL!"});
    expect(value(runtime, 1, 2)).toEqual({kind: "number", value: 3});
    const before = runtime.snapshot(), document = before.document();
    const changed = await commit(runtime, shape("=9"));
    expect(value(runtime, 1, 0)).toEqual({kind: "number", value: 9});
    expect(value(runtime, 1, 2)).toBeNull();
    expect([0, 1, 2].map(row => value(runtime, row, 1))).toEqual(
      [4, 5, 6].map(value => ({kind: "number", value})));
    expect(value(runtime, 4, 0)).toBeNull();
    expect(value(runtime, 4, 1)).toEqual({kind: "number", value: 6});
    strictReload(runtime, options);
    const after = runtime.snapshot().document();
    expect(before.document()).toEqual(document);
    expect((await runtime.restore(changed.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.restore(changed.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect(runtime.snapshot().document().results.cells).toEqual(after.results.cells);
  } finally {runtime.dispose();}
});

it("retains removed and changed program owners for cleanup during a public move that requests full calculation", async () => {
  const runtime = createWorkbookRuntime(options, onError);
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=7"}, {row: 0, col: 3, input: "={9;8;7}"},
      {row: 4, col: 4, input: "=A1+D1+D2+D3"},
    ]});
    const before = runtime.snapshot(), document = before.document();
    const moved = await commit(runtime, {kind: "range.move", sourceSheetId: "sheet-1", targetSheetId: "sheet-1",
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 0, col: 3}});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    expect(value(runtime, 0, 3)).toEqual({kind: "number", value: 7});
    for (const row of [1, 2]) expect(runtime.snapshot().cell("sheet-1", {row, col: 3})).toBeUndefined();
    expect(value(runtime, 4, 4)).toEqual({kind: "number", value: 14});
    expect(runtime.snapshot().document().results.formulaEvaluations["sheet-1"].map(({row, col}) => [row, col])).toEqual([[0, 3], [4, 4]]);
    strictReload(runtime, options);
    const after = runtime.snapshot().document();
    expect(before.document()).toEqual(document);
    expect((await runtime.restore(moved.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.restore(moved.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "11"}]});
    expect(value(runtime, 4, 4)).toEqual({kind: "number", value: 22});
    expect(runtime.snapshot().document().results.formulaEvaluations["sheet-1"].map(({row, col}) => [row, col])).toEqual([[4, 4]]);
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});
