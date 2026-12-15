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
      expect(entry.data).toEqual({timeZoneOffsetMinutes: after.results.evaluation.timeZoneOffsetMinutes, time: after.results.evaluation.time, randomSeed: after.results.evaluation.randomSeed});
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
    expect(value(runtime, 4, 0)).toEqual({kind: "number", value: 0});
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
      {row: 4, col: 4, input: "=A1*2+D2+D3"},
    ]});
    const before = runtime.snapshot(), document = before.document();
    const moved = await commit(runtime, {kind: "range.move", sourceSheetId: "sheet-1", targetSheetId: "sheet-1",
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 0, col: 3}});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    expect(value(runtime, 0, 3)).toEqual({kind: "number", value: 7});
    for (const row of [1, 2]) expect(runtime.snapshot().cell("sheet-1", {row, col: 3})).toBeUndefined();
    // Track the moved source twice, retaining numeric cleanup coverage without
    // expecting an overwritten destination reference to bind its replacement.
    expect(runtime.snapshot().cell("sheet-1", {row: 4, col: 4})?.input).toBe("=D1*2+D2+D3");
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

it("fully orders dense cross-sheet ranges and preserves mixed program slots after edits across row and column blocks", async () => {
  const runtime = createWorkbookRuntime({...options, rows: 80}, onError);
  try {
    await commit(runtime, {kind: "sheet.create", name: "Data"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes:
      Array.from({length: 73}, (_, row) => ({row, col: 0, input: `=${row + 1}`}))});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 72}, (_, row) => Array.from({length: 9}, (_, col) =>
        ({row, col, input: `=SUM(Data!$A${row + 1}:$A${row + 2})+${col}`}))).flat()});
    const dense = runtime.snapshot().document();
    expect(dense.results.formulaEvaluations["sheet-1"]).toHaveLength(648);
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect(runtime.snapshot().document().results.cells).toEqual(dense.results.cells);
    for (const [row, expected] of [[0, 3], [7, 17], [8, 19], [63, 129], [64, 131], [71, 145]])
      expect(value(runtime, row, 0)).toEqual({kind: "number", value: expected});
    strictReload(runtime, options);

    await commit(runtime, {kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=99"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 7, col: 7, input: "=Rate"}, {row: 7, col: 8, input: "=H8*2"},
      {row: 8, col: 7, input: "=1+"}, {row: 8, col: 8, input: "=H9"},
      {row: 63, col: 7, input: ""}, {row: 63, col: 8, input: "=H64"},
      {row: 64, col: 7, input: "=42"}, {row: 64, col: 8, input: "=H65+1"},
    ]});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 7, col: 0, input: "=100"}]});
    const before = runtime.snapshot(), document = before.document();
    const recalculated = await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect(value(runtime, 6, 0)).toEqual({kind: "number", value: 107});
    expect(value(runtime, 7, 0)).toEqual({kind: "number", value: 109});
    expect([7, 8].map(col => value(runtime, 7, col))).toEqual([{kind: "number", value: 99}, {kind: "number", value: 198}]);
    for (const col of [7, 8]) expect(value(runtime, 8, col)).toEqual({kind: "error", type: "#NAME?", message: "Unexpected token '' at position 2"});
    expect(runtime.snapshot().cell("sheet-1", {row: 63, col: 7})).toBeUndefined();
    expect(value(runtime, 63, 8)).toEqual({kind: "number", value: 0});
    expect([7, 8].map(col => value(runtime, 64, col))).toEqual([{kind: "number", value: 42}, {kind: "number", value: 43}]);
    const after = runtime.snapshot().document();
    expect(after.results.cells).toEqual(document.results.cells);
    expect(before.document()).toEqual(document);
    strictReload(runtime, options);
    expect((await runtime.restore(recalculated.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.restore(recalculated.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("fully orders sparse formulas with complete named and structured-reference fallback and spill aliases", async () => {
  const runtime = createWorkbookRuntime({...options, rows: 80}, onError);
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "=3"}, {row: 2, col: 0, input: "=5"},
    ]});
    await commit(runtime, {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    await commit(runtime, {kind: "name.setFormula", name: "Revenue", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=SUM(Sales[Amount])"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 6, input: "=H65+SUM(Sales[Amount])+Revenue"},
      {row: 7, col: 7, input: "=SUM(Sales[Amount])"}, {row: 8, col: 8, input: "=Revenue+H8"},
      {row: 31, col: 7, input: "=1+"}, {row: 32, col: 8, input: "=42"},
      {row: 63, col: 7, input: "=I65"}, {row: 64, col: 7, input: "={10,20}"},
      {row: 65, col: 8, input: "=H64+I9"},
    ]});
    const before = runtime.snapshot().document();
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect([value(runtime, 0, 6), value(runtime, 7, 7), value(runtime, 8, 8), value(runtime, 63, 7), value(runtime, 65, 8)])
      .toEqual([26, 8, 16, 20, 36].map(value => ({kind: "number", value})));
    expect(value(runtime, 31, 7)).toEqual({kind: "error", type: "#NAME?", message: "Unexpected token '' at position 2"});
    expect(value(runtime, 32, 8)).toEqual({kind: "number", value: 42});
    expect(runtime.snapshot().cell("sheet-1", {row: 64, col: 8})?.spill).toEqual({kind: "child", anchor: {row: 64, col: 7}});
    expect(runtime.snapshot().document().results.cells).toEqual(before.results.cells);
    strictReload(runtime, options);
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "=7"}]});
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect([value(runtime, 0, 6), value(runtime, 7, 7), value(runtime, 8, 8), value(runtime, 65, 8)])
      .toEqual([30, 10, 20, 40].map(value => ({kind: "number", value})));
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("meters full ordering edges separately for each formula and rejects an over-budget unselected branch without publication", async () => {
  const limitedOptions = {...options, rows: 40, calculationLimits: {maxDependencyEdges: 2}};
  const runtime = createWorkbookRuntime(limitedOptions, onError);
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 30}, (_, row) => [
        {row, col: 0, input: `=B${row + 1}+C${row + 1}`}, {row, col: 1, input: "=1"}, {row, col: 2, input: "=2"},
      ]).flat()});
    await commit(runtime, {kind: "workbook.recalculate", mode: "all"});
    expect(value(runtime, 0, 0)).toEqual({kind: "number", value: 3});
    expect(value(runtime, 29, 0)).toEqual({kind: "number", value: 3});
    expect(runtime.snapshot().document().results.formulaEvaluations["sheet-1"]).toHaveLength(90);
    strictReload(runtime, limitedOptions);
  } finally {runtime.dispose();}

  const wide = createWorkbookRuntime(limitedOptions, onError);
  try {
    await commit(wide, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=IF(FALSE,SUM(B1:B3),1)"}]});
    await commit(wide, {kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 3}, (_, row) => ({row, col: 1, input: "=1"}))});
    expect(value(wide, 0, 0)).toEqual({kind: "number", value: 1});
    const before = wide.snapshot(), document = before.document();
    let publications = 0;
    const unsubscribe = wide.subscribe(() => publications++);
    expect(await wide.execute({kind: "workbook.recalculate", mode: "all"}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDependencyEdges"});
    unsubscribe();
    expect(publications).toBe(0);
    expect(wide.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
    await commit(wide, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=B1+B2"}]});
    await commit(wide, {kind: "workbook.recalculate", mode: "all"});
    expect(value(wide, 0, 0)).toEqual({kind: "number", value: 2});
    strictReload(wide, limitedOptions);
  } finally {wide.dispose();}
});
