import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookHistoryChange} from "../index";
import {runSequence, type HarnessStep} from "./helpers/differential-sequence";

// A circular formula keeps its spill geometry and every cell of it shows #CYCLE! (owner decision Q2,
// 2026-10-10). Excel 16.113.3 (2026-10-10) keeps the geometry too but shows order-dependent 0 / stale
// values in the range, which Q2 replaces. Every case also runs through the differential harness: every
// committed step must survive strict export->load (the load recomputes from scratch) and undo/redo.
const col = (c: number) => String.fromCharCode(65 + c);
const write = (cell: string, input: string, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "cells.write", sheetId, writes: [{row: Number(cell.slice(1)) - 1, col: cell.charCodeAt(0) - 65, input}]});
const undo: HarnessStep = {kind: "@undo"};

async function resultsAfter(steps: readonly HarnessStep[], sheets = 1, sheetId = "sheet-1"): Promise<Record<string, string>> {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (let index = 1; index < sheets; index++) expect((await runtime.execute({kind: "sheet.create", name: `Sheet${index + 1}`})).status).toBe("committed");
    const history: WorkbookHistoryChange[] = [];
    for (const step of steps) {
      if (step.kind === "@undo") { expect((await runtime.restore(history.pop()!, "undo")).status).toBe("committed"); continue; }
      if (step.kind === "@redo") throw new Error("redo is not used here");
      const outcome = await runtime.execute(step);
      if (outcome.status !== "committed") throw new Error(`command rejected: ${JSON.stringify(outcome)}`);
      history.push(outcome.commit.history);
    }
    const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const out: Record<string, string> = {};
    for (const cell of doc.results.cells[sheetId] as {row: number; col: number; data: {value: string | number | boolean | {kind: "error"; type: string} | {kind: "number"; value: number} | null; spill?: {kind: string; height?: number; width?: number}}}[]) {
      const v = cell.data.value, s = cell.data.spill;
      const text = v !== null && typeof v === "object" ? (v.kind === "error" ? v.type : String(v.value)) : JSON.stringify(v);
      out[`${col(cell.col)}${cell.row + 1}`] = text + (s?.kind === "anchor" ? `[${s.height}x${s.width}]` : s ? "[child]" : "");
    }
    return out;
  } finally { runtime.dispose(); }
}

async function expectConsistent(steps: readonly HarnessStep[], sheets = 1): Promise<void> {
  const rejections: string[] = [];
  expect(await runSequence(steps, {rows: 30, cols: 12, sheets, length: 0}, rejections)).toBeNull();
  expect(rejections).toEqual([]); // every step is a valid command and must commit
}

/** Anchors and plain cells verbatim; spill children counted by value (a big range is not worth listing). */
function shape(results: Record<string, string>): {cells: Record<string, string>; children: Record<string, number>} {
  const cells: Record<string, string> = {}, children: Record<string, number> = {};
  for (const [cell, text] of Object.entries(results)) {
    if (text.endsWith("[child]")) children[text] = (children[text] ?? 0) + 1; else cells[cell] = text;
  }
  return {cells, children};
}

it("a formula whose spill covers a cell it reads keeps its spill and shows #CYCLE! in every cell (owner decision Q2)", async () => {
  const steps = [write("A1", "={1;2;3}+A3")];
  await expectConsistent(steps);
  // Excel 16.113.3 2026-10-10: A1:A3 spill and the formula is flagged circular. Q2: all three show #CYCLE!.
  expect(await resultsAfter(steps)).toEqual({A1: "#CYCLE![3x1]", A2: "#CYCLE![child]", A3: "#CYCLE![child]"});
});

it("a spill blocked by a typed value is #SPILL! and not circular through that range (Excel 16.113.3 2026-10-10)", async () => {
  const steps = [write("A2", "5"), write("A1", "=A2:A4*2")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({A1: "#SPILL!", A2: "5"});
});

it("two formulas that each read the other's spill form a cycle whichever is entered first (owner decision Q2)", async () => {
  // A1 spills A1:A2 and reads C2; C1 spills C1:C2 and reads A2. Excel flags both circular; Q2 shows #CYCLE! in all four cells.
  const expected = {A1: "#CYCLE![2x1]", A2: "#CYCLE![child]", C1: "#CYCLE![2x1]", C2: "#CYCLE![child]"};
  for (const steps of [[write("A1", "=C2+{1;2}"), write("C1", "=A2+{10;20}")], [write("C1", "=A2+{10;20}"), write("A1", "=C2+{1;2}")]]) {
    await expectConsistent(steps);
    expect(await resultsAfter(steps)).toEqual(expected);
  }
});

it("a TRANSPOSE that reads its own spill and a SEQUENCE over it resolve the same in both entry orders (seed 190 shape)", async () => {
  // C10 =TRANSPOSE(D4:F12) spills 3x9 over D10:K12, inside its own source: circular, geometry kept (Q2: all #CYCLE!).
  // B11 =SEQUENCE(3,3) wants B11:D13, which overlaps that spill. Excel's winner depends on entry order
  // (B11 first: C10 #SPILL!; C10 first: C10 spills, flagged circular, B11 #SPILL!). Today C10 wins in both orders;
  // the spill-collision-priority slice (S3) decides the order-dependent part. What is pinned here is determinism
  // and that live equals the strict reload.
  const expectedCells = {C10: "#CYCLE![3x9]", B11: "#SPILL!"};
  for (const steps of [[write("B11", "=SEQUENCE(3,3)"), write("C10", "=TRANSPOSE(D4:F12)")], [write("C10", "=TRANSPOSE(D4:F12)"), write("B11", "=SEQUENCE(3,3)")]]) {
    await expectConsistent(steps);
    expect(shape(await resultsAfter(steps))).toEqual({cells: expectedCells, children: {"#CYCLE![child]": 26}});
  }
});

it("a spill that reads itself through a second formula never fails the command or the reload (seed 129 shape)", async () => {
  // sheet-2: C3 =B2:D14*2 spills 13x3 over its own source, D1 =UNIQUE(A1:C9) reads that spill. This pair used to throw
  // "Formula spill dependencies did not stabilize." (and the exported file then failed to load).
  const first = [write("C3", "=B2:D14*2", "sheet-2"), write("D1", "=UNIQUE(A1:C9)", "sheet-2")];
  await expectConsistent(first, 2);
  await expectConsistent([first[1], first[0]], 2);
  for (const steps of [first, [first[1], first[0]]]) {
    expect(shape(await resultsAfter(steps, 2, "sheet-2"))).toEqual({cells: {D1: "#CYCLE!", C3: "#CYCLE![13x3]"}, children: {"#CYCLE![child]": 38}});
  }
});

it("a formula reached late by a cycle is a member however the cells are evaluated (seed 62 shape)", async () => {
  // D10 and D12 read each other; F4 reads D10 (D6:E11) and D12 reads F4, so F4 is on the cycle too even though a
  // depth-first walk from D12 never has it on its path. Entry order must not decide the three results.
  const cells = {F4: "#CYCLE!", D10: "#CYCLE!", D12: "#CYCLE!"};
  for (const steps of [
    [write("D10", "=AVERAGE(C5:D12)"), write("D12", "=D10+F4*2"), write("F4", "=COUNT(D6:E11)+1")],
    [write("F4", "=COUNT(D6:E11)+1"), write("D12", "=D10+F4*2"), write("D10", "=AVERAGE(C5:D12)")],
  ]) {
    await expectConsistent(steps);
    expect(await resultsAfter(steps)).toEqual(cells);
  }
});

it("a geometry with no fixed point settles on a plain #CYCLE! for the formulas that flip (seed 182 shape)", async () => {
  // A9 =C4:D7*2 spills 4x2 over A9:B12; A8 =UNIQUE(B3:D11) reads B9 (inside that spill). If A8 is circular its spill
  // is one row (blank reads), which fits; if it is not, its spill is two rows and collides with A9. Each answer
  // implies the other, so A8 flips from one pass to the next. Rule (calculation.ts, M4): a formula whose membership
  // flips between consecutive passes from the third pass on is frozen as a plain #CYCLE! without a spill.
  const expected = {A8: "#CYCLE!", A9: "0[4x2]"};
  for (const steps of [[write("A9", "=C4:D7*2", "sheet-2"), write("A8", "=UNIQUE(B3:D11)", "sheet-2")], [write("A8", "=UNIQUE(B3:D11)", "sheet-2"), write("A9", "=C4:D7*2", "sheet-2")]]) {
    await expectConsistent(steps, 2);
    expect(shape(await resultsAfter(steps, 2, "sheet-2"))).toEqual({cells: expected, children: {"0[child]": 7}});
  }
});

it("a circular UNIQUE whose rows change with an undone edit still reloads to the same document (seed 143 shape)", async () => {
  // This sequence used to throw "Formula spill dependencies did not stabilize." on the last command.
  const steps = [write("A3", "=UNIQUE(A2:F12)"), write("F11", "2024-04-16"), undo, write("D2", `=IF(B4>3,D3,"x")`)];
  await expectConsistent(steps);
  expect(shape(await resultsAfter(steps))).toEqual({cells: {D2: "#CYCLE!", A3: "#CYCLE![1x6]"}, children: {"#CYCLE![child]": 5}});
});

it("a cycle member's would-be spill is revisited when a typed value blocks it (seed 122 shape)", async () => {
  // C9 =UNIQUE(A2:E5) is circular through C2's spill, so it spills one row (C9:G9) from blank reads. Without the
  // cycle it would spill two rows and D10 is inside them, so typing FALSE in D10 must turn C9 into #SPILL!
  // (that is what the strict reload computes). The member therefore depends on the occupancy of its broken-cycle shape.
  const sheet = "sheet-3";
  const steps: HarnessStep[] = [
    write("E9", "=COUNT(A2:E10)+1", sheet),
    {kind: "sheet.spliceAxis", sheetId: sheet, axis: "column", operation: "insert", index: 2, count: 2}, undo,
    write("C2", "=UNIQUE(D6:F11)", sheet),
    {kind: "sheet.spliceAxis", sheetId: sheet, axis: "row", operation: "delete", index: 4, count: 2},
    write("C9", "=UNIQUE(A2:E5)", sheet), write("D10", "FALSE", sheet),
  ];
  await expectConsistent(steps, 3);
  expect(shape(await resultsAfter(steps, 3, sheet))).toEqual({
    cells: {C2: "#CYCLE![1x3]", E7: "#CYCLE!", C9: "#SPILL!", D10: "false"}, children: {"#CYCLE![child]": 2},
  });
});

it("a member of one cycle sees another cycle's member as #CYCLE!, not blank (owner decision Q2)", async () => {
  // C1 and C2 read each other. D1 and D2 read each other, and D1 also reads C1 to size its spill:
  // two columns when C1 is an error, one when it is blank. Only D2 is blank to D1; C1 is #CYCLE!.
  const steps = [write("C1", "=C2+1"), write("C2", "=C1"), write("D2", "=D1"), write("D1", "=SEQUENCE(1,IF(ISERROR(C1),2,1))+0*D2")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({C1: "#CYCLE!", C2: "#CYCLE!", D1: "#CYCLE![1x2]", E1: "#CYCLE![child]", D2: "#CYCLE!"});
});

it("a formula frozen by the tie-break is recalculated when the cycle it belonged to goes away", async () => {
  // A4 ={1;2}+C3 and A1 =UNIQUE(A1:D5) read each other's spills with no fixed point, so both are frozen as #CYCLE!.
  // Replacing A1 by a literal removes the cycle: A4 must spill again (A4=1, A5=2) exactly as a reload computes.
  const cycle = [write("A4", "={1;2}+C3"), write("A1", "=UNIQUE(A1:D5)")];
  await expectConsistent(cycle);
  const steps = [...cycle, write("A1", "1")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({A1: "1", A4: "1[2x1]", A5: "2[child]"});
});

// S3 target (spill-collision-priority slice), no cycle involved, deliberately not a test yet (the repo's test lint
// forbids skipped tests): D5 =SEQUENCE(12,2), then B10 =SEQUENCE(2,3), then F4 =SUM(B9:B13) must pass runSequence.
// A spill that is showing keeps its cells, so live shows D5 spilled and #SPILL! at B10, but the reload evaluates B10
// first (F4 reads it) and gives it the cells. Turn this into a test when S3 lands.
