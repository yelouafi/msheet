import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
import {runSequence} from "./helpers/differential-sequence";

// A blocked or circular spill makes the calculation run a second time from scratch, as a load would (see
// planCalculation). That second run must cost only what is involved in the blocked/circular spill: unrelated
// formulas neither spend the command's budget a second time nor run their implementations again.
const write = (writes: {row: number; col: number; input: string}[]): WorkbookCommand => ({kind: "cells.write", sheetId: "sheet-1", writes});

it("an edit next to a blocked spill does not spend the evaluation budget twice on unrelated dependents", async () => {
  const runtime = createWorkbookRuntime({rows: 120, cols: 10, formulaFunctionPacks: fullPreset, calculationLimits: {maxFormulaEvaluations: 150}}, () => {});
  try {
    const setup = [
      write([{row: 0, col: 0, input: "1"}]),
      write(Array.from({length: 100}, (_, i) => ({row: i, col: 1, input: "=A1+1"}))),
      write([{row: 0, col: 4, input: "={1,2}+A1"}]),
      write([{row: 0, col: 5, input: "block"}]), // F1 blocks E1's spill: E1 is #SPILL!
    ];
    for (const command of setup) expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 4})?.value).toEqual({kind: "error", type: "#SPILL!"});
    // 101 formulas depend on A1: one evaluation each fits in 150, two do not.
    expect((await runtime.execute(write([{row: 0, col: 0, input: "2"}]))).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 99, col: 1})?.value).toEqual({kind: "number", value: 3});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 4})?.value).toEqual({kind: "error", type: "#SPILL!"});
  } finally { runtime.dispose(); }
});

it("an unrelated volatile extension runs once per command even when a blocked spill is recalculated", async () => {
  let calls = 0;
  const counter = {functions: [{id: "counter", canonicalName: "COUNTER", category: "test", volatile: true, impl: () => ({kind: "number" as const, value: ++calls})}]};
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [...fullPreset, counter]}, () => {});
  try {
    for (const command of [write([{row: 0, col: 0, input: "1"}]), write([{row: 5, col: 0, input: "=COUNTER()"}]),
      write([{row: 0, col: 4, input: "={1,2}+A1"}]), write([{row: 0, col: 5, input: "block"}])]) expect((await runtime.execute(command)).status).toBe("committed");
    const before = calls;
    expect((await runtime.execute(write([{row: 0, col: 0, input: "2"}]))).status).toBe("committed");
    expect(calls - before).toBe(1);
    expect(runtime.snapshot().cell("sheet-1", {row: 5, col: 0})?.value).toEqual({kind: "number", value: before + 1});
  } finally { runtime.dispose(); }
});

it("a reader outside the restart sees the spill that kept its cells, not the circular one that grew over them (seed 197 shape)", async () => {
  // E14 =B10:E13*2 spills 4x4 first and holds F14; when F10 grows F13 =UNIQUE(E5:F13) (circular) to two rows it would
  // cover F14, which E14 holds, so F13 is #SPILL! (Excel 16.113.3 2026-10-10: a growing spill never takes cells
  // another showing spill holds) and H1 =F14, outside the restart's scope, reads E14's 0.
  const steps: WorkbookCommand[] = [write([{row: 0, col: 7, input: "=F14"}]), write([{row: 1, col: 1, input: "=IFERROR(F14/D4,0)"}]),
    write([{row: 12, col: 5, input: "=UNIQUE(E5:F13)"}]), write([{row: 13, col: 4, input: "=B10:E13*2"}]), write([{row: 9, col: 5, input: "=SUM(A4:A8)"}])];
  const rejections: string[] = [];
  expect(await runSequence(steps, {rows: 30, cols: 12, sheets: 1, length: 0}, rejections)).toBeNull();
  expect(rejections).toEqual([]);
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const step of steps) expect((await runtime.execute(step)).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 7})?.value).toEqual({kind: "number", value: 0});
    expect(runtime.snapshot().cell("sheet-1", {row: 12, col: 5})?.value).toEqual({kind: "error", type: "#SPILL!"});
    expect(runtime.snapshot().cell("sheet-1", {row: 13, col: 4})?.value).toEqual({kind: "number", value: 0});
  } finally { runtime.dispose(); }
});

it("volatile results of formulas inside the restart's scope survive reload and undo/redo exactly", async () => {
  // A9 spills random numbers over the cell A8 =UNIQUE(B3:D11) reads, so both are recalculated by the restart. The values A9
  // shows (RANDARRAY and NOW alike) must be the ones saved with the document, whatever the restart drew.
  const steps: WorkbookCommand[] = [write([{row: 8, col: 0, input: "=RANDARRAY(4,2)+RAND()-RAND()+NOW()"}]), write([{row: 7, col: 0, input: "=UNIQUE(B3:D11)"}])];
  const rejections: string[] = [];
  expect(await runSequence(steps, {rows: 30, cols: 12, sheets: 1, length: 0}, rejections)).toBeNull();
  expect(rejections).toEqual([]);
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const step of steps) expect((await runtime.execute(step)).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 8, col: 0})?.value).toMatchObject({kind: "number"});
    expect(runtime.snapshot().cell("sheet-1", {row: 11, col: 1})?.value).toMatchObject({kind: "number"});
  } finally { runtime.dispose(); }
});

it("a reader outside the restart's scope sees the cell the restart finally shows (A2 spill with a volatile, H1 =B2, a loser B1)", async () => {
  let calls = 0;
  const counter = {functions: [{id: "counter", canonicalName: "COUNTER", category: "test", volatile: true, impl: () => ({kind: "number" as const, value: ++calls})}]};
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [...fullPreset, counter]}, () => {});
  try {
    for (const command of [write([{row: 1, col: 0, input: "={1,2}+COUNTER()"}]), write([{row: 0, col: 7, input: "=B2"}]), write([{row: 0, col: 1, input: "={10;20}"}])])
      expect((await runtime.execute(command)).status).toBe("committed");
    const b2 = runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value;
    expect(b2).toMatchObject({kind: "number"});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 7})?.value).toEqual(b2);
  } finally { runtime.dispose(); }
});
