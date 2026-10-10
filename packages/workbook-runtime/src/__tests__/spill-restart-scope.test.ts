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

it("a reader of cells the restart changes is calculated again (seed 197 shape with a reader)", async () => {
  // Calculated from scratch, F13 =UNIQUE(E5:F13) (circular, 2x2) keeps F14 and E14 =B10:E13*2 is #SPILL!. The first run
  // had it the other way round, so H1 =F14 (outside the restart's scope) read 0 there and must read #CYCLE! after it.
  const steps: WorkbookCommand[] = [write([{row: 0, col: 7, input: "=F14"}]), write([{row: 1, col: 1, input: "=IFERROR(F14/D4,0)"}]),
    write([{row: 12, col: 5, input: "=UNIQUE(E5:F13)"}]), write([{row: 13, col: 4, input: "=B10:E13*2"}]), write([{row: 9, col: 5, input: "=SUM(A4:A8)"}])];
  const rejections: string[] = [];
  expect(await runSequence(steps, {rows: 30, cols: 12, sheets: 1, length: 0}, rejections)).toBeNull();
  expect(rejections).toEqual([]);
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const step of steps) expect((await runtime.execute(step)).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 7})?.value).toEqual({kind: "error", type: "#CYCLE!"});
    expect(runtime.snapshot().cell("sheet-1", {row: 13, col: 4})?.value).toEqual({kind: "error", type: "#SPILL!"});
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
