import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";

type Snapshot = ReturnType<WorkbookRuntime["snapshot"]>;
type Write = (row: number, col: number, input: string, verify?: (snapshot: Snapshot) => void) => Promise<void>;
const sheetId = "sheet-1";

it("spills INDEX projections over computed array sources from the formula anchor", async () => {
  await scenario(async write => {
    for (let row = 0; row < 3; row++) for (let col = 0; col < 3; col++) await write(row, col, String(row * 3 + col + 1));
    await write(0, 4, "=INDEX(TAKE(A1:C3,2),0,2)", snapshot => spill(snapshot, 1, 2, [2, 5]));
    await write(1, 1, "50", snapshot => spill(snapshot, 1, 2, [2, 50]));
  });
});
it("spills matched xlookup rows from the formula anchor", async () => {
  await scenario(async write => {
    await write(0, 0, "apples"); await write(1, 0, "bananas"); await write(2, 0, "carrots");
    await write(0, 1, "10"); await write(0, 2, "100"); await write(1, 1, "20"); await write(1, 2, "200"); await write(2, 1, "30"); await write(2, 2, "300");
    await write(0, 4, '=XLOOKUP("bananas",A1:A3,B1:C3)', snapshot => spill(snapshot, 2, 1, [20, 200]));
  });
});
it("spills matched xlookup columns from the formula anchor", async () => {
  await scenario(async write => {
    await write(0, 0, "Q1"); await write(0, 1, "Q2"); await write(0, 2, "Q3");
    await write(1, 0, "100"); await write(1, 1, "125"); await write(1, 2, "150");
    await write(2, 0, "10"); await write(2, 1, "12.5"); await write(2, 2, "15");
    await write(0, 4, '=XLOOKUP("Q2",A1:C1,A2:C3)', snapshot => spill(snapshot, 1, 2, [125, 12.5]));
  });
});

function spill(snapshot: Snapshot, width: number, height: number, values: number[]) {
  const anchor = {row: 0, col: 4};
  for (const [index, value] of values.entries()) {
    const coord = {row: Math.floor(index / width), col: 4 + index % width};
    const cell = snapshot.cell(sheetId, coord);
    expect(cell?.value).toEqual({kind: "number", value});
    expect(cell?.spill).toEqual(index === 0 ? {kind: "anchor", width, height} : {kind: "child", anchor});
  }
}

async function scenario(run: (write: Write) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const write: Write = async (row, col, input, verify) => {
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected projection write");
    expect(runtime.snapshot().cell(sheetId, {row, col})?.input).toBe(input);
    verify?.(runtime.snapshot());
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    verify?.(runtime.snapshot());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected projection reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); verify?.(loaded.runtime.snapshot());}
    finally {loaded.runtime.dispose();}
  };
  try {await run(write);} finally {runtime.dispose();}
}
