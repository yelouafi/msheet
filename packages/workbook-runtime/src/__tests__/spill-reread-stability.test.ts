import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
import {runSequence, type HarnessStep} from "./helpers/differential-sequence";

// Expected values come from real Excel 16.113.3 (2026-10-10). Every step is also checked by the
// differential harness: strict export->load equals live, and undo/redo land on exact versions.
const config = {rows: 30, cols: 12, sheets: 1, length: 0};
const col = (c: number) => String.fromCharCode(65 + c);
const write = (cell: string, input: string): WorkbookCommand =>
  ({kind: "cells.write", sheetId: "sheet-1", writes: [{row: Number(cell.slice(1)) - 1, col: cell.charCodeAt(0) - 65, input}]});

async function resultsAfter(steps: readonly WorkbookCommand[]): Promise<Record<string, string>> {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const step of steps) expect((await runtime.execute(step)).status).toBe("committed");
    const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const out: Record<string, string> = {};
    for (const cell of doc.results.cells["sheet-1"] as {row: number; col: number; data: {value: string | number | boolean | {kind: "error"; type: string} | {kind: "number"; value: number} | null; spill?: {kind: string; height?: number; width?: number}}}[]) {
      const v = cell.data.value, s = cell.data.spill;
      const text = v !== null && typeof v === "object" ? (v.kind === "error" ? v.type : String(v.value)) : JSON.stringify(v);
      out[`${col(cell.col)}${cell.row + 1}`] = text + (s?.kind === "anchor" ? `[${s.height}x${s.width}]` : s ? "[child]" : "");
    }
    return out;
  } finally { runtime.dispose(); }
}
const expectConsistent = async (steps: readonly HarnessStep[]) => {
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections).toEqual([]); // every step is a valid command and must commit
};

it("replacing a spill anchor with a formula reading its old range is not a cycle (Excel 16.113.3 2026-10-10)", async () => {
  const steps = [write("A6", "=SEQUENCE(4,2)"), write("A6", `=B8&"-"&E3`)];
  await expectConsistent(steps);
  // Excel shows "-" in A6 and no spill.
  const results = await resultsAfter(steps);
  expect(results["A6"]).toBe(`"-"`);
  expect(Object.keys(results)).toEqual(["A6"]);
});

it("a spill that lands on a cell read earlier in the pass is still detected as circular (Excel 16.113.3 2026-10-10)", async () => {
  const circular = [write("C13", "=B1:E3*1"), write("D3", "=E14+D6*2")];
  await expectConsistent(circular);
  // Excel flags D3 as circular: C13 spills over E14 and reads D3 through B1:E3.
  expect((await resultsAfter(circular))["D3"]).toBe("#CYCLE!");

  const released = [...circular, write("C13", "=D4:D8*2")];
  await expectConsistent(released);
  // Excel: D3 = 0 and C13 spills a 5x1 block of 0 (C13:C17) once the circular read is gone.
  expect(await resultsAfter(released)).toEqual({
    C13: "0[5x1]", C14: "0[child]", C15: "0[child]", C16: "0[child]", C17: "0[child]", D3: "0",
  });
});

it("a reader evaluated before a re-evaluated anchor spills again sees the new value (Excel 16.113.3 2026-10-10)", async () => {
  // The anchor keeps its extent, so the spill map is unchanged. INDIRECT hides the dependency from
  // static ordering, so B1 runs before A5 and B7 after it.
  const steps: WorkbookCommand[] = [
    write("A5", "=SEQUENCE(2)"),
    {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 1, input: '=INDIRECT("A6")'}, {row: 6, col: 1, input: '=INDIRECT("A6")'}, {row: 4, col: 0, input: "=SEQUENCE(2)*10"}]},
  ];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({A5: "10[2x1]", A6: "20[child]", B1: "20", B7: "20"});
});

it("a range read made before a re-evaluated anchor spills again sees the new values (Excel 16.113.3 2026-10-10)", async () => {
  // INDIRECT hides the dependency from static ordering, so B1 sums A6:A7 before A5 spills.
  const steps: WorkbookCommand[] = [
    write("A5", "=SEQUENCE(2)"),
    {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 1, input: '=SUM(INDIRECT("A6:A7"))'}, {row: 4, col: 0, input: "=SEQUENCE(2)*10"}]},
  ];
  await expectConsistent(steps);
  // A6 = 20 and A7 is empty, so B1 = 20.
  expect(await resultsAfter(steps)).toEqual({A5: "10[2x1]", A6: "20[child]", B1: "20"});
});

it("a valid 3x3 spill commits with its nine values (Excel 16.113.3 2026-10-10)", async () => {
  const steps = [write("B2", "=SEQUENCE(3,3)")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({
    B2: "1[3x3]", C2: "2[child]", D2: "3[child]", B3: "4[child]", C3: "5[child]", D3: "6[child]", B4: "7[child]", C4: "8[child]", D4: "9[child]",
  });
});

it("a range read that triggers a spill onto its own earlier cells settles on the new values (Excel 16.113.3 2026-10-10)", async () => {
  // Reading B4 inside D1's range evaluates A2, which spills onto B3, a cell of the same range
  // that was already read. The re-spill keeps its extent, so only the read itself shows the staleness.
  const steps: WorkbookCommand[] = [
    write("A2", "=SEQUENCE(2,2)"),
    {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 3, input: '=SUM(INDIRECT("B3:B4"))'}, {row: 3, col: 1, input: '=INDIRECT("A2")'}, {row: 1, col: 0, input: "=SEQUENCE(2,2)*10"}]},
  ];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({
    A2: "10[2x2]", B2: "20[child]", A3: "30[child]", B3: "40[child]", B4: "10", D1: "50",
  });
});
