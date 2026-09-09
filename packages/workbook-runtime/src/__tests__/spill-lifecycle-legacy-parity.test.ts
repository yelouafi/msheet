import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";
type Snapshot = ReturnType<WorkbookRuntime["snapshot"]>;
type Verify = (snapshot: Snapshot) => void;
type Commit = (command: WorkbookCommand, verify?: Verify) => Promise<void>;
type Write = (row: number, col: number, input: string, verify?: Verify) => Promise<void>;

it("returns #SPILL! when a spill target is blocked and spills once the blocker is cleared", async () => {
  await scenario(async (write, commit) => {
    await indexSources(write); await write(1, 3, "blocked");
    await write(0, 3, "=INDEX(A1:B3,0,2)", snapshot => {
      expect(cell(snapshot, 0)?.value).toMatchObject({kind: "error", type: ErrorType.SPILL});
      expect(cell(snapshot, 1)?.value).toBe("blocked"); expect(cell(snapshot, 2)).toBeUndefined();
    });
    await commit({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 1, col: 3}, end: {row: 1, col: 3}}]}, snapshot => numbers(snapshot, [10, 20, 30]));
  });
});
it("clears an existing spill footprint when the anchor formula cell is replaced", async () => {
  await scenario(async write => {
    await indexSources(write);
    await write(0, 3, "=INDEX(A1:B3,0,2)", snapshot => numbers(snapshot, [10, 20, 30]));
    await write(0, 3, "99", snapshot => {
      expect(cell(snapshot, 0)?.value).toEqual({kind: "number", value: 99}); expect(cell(snapshot, 0)?.spill).toBeUndefined();
      expect(cell(snapshot, 1)).toBeUndefined(); expect(cell(snapshot, 2)).toBeUndefined();
    });
  });
});
it("blocks a spill when a child cell is edited directly", async () => {
  await scenario(async write => {
    await write(0, 0, "1"); await write(1, 0, "2"); await write(2, 0, "3");
    await write(0, 3, "=FILTER(A1:A3,A1:A3>0)", snapshot => numbers(snapshot, [1, 2, 3]));
    await write(1, 3, "99", snapshot => {
      expect(cell(snapshot, 1)).toMatchObject({input: "99", value: {kind: "number", value: 99}});
      expect(cell(snapshot, 1)?.spill).toBeUndefined(); expect(cell(snapshot, 2)).toBeUndefined();
      expect(cell(snapshot, 0)?.value).toMatchObject({kind: "error", type: ErrorType.SPILL});
    });
  });
});
it("spills lifted comparison results and preserves error cells", async () => {
  await scenario(async write => {
    await write(0, 0, "1"); await write(1, 0, "=NA()"); await write(2, 0, "3");
    await write(0, 3, "=A1:A3>0", snapshot => {
      expect(cell(snapshot, 0)?.value).toBe(true); expect(cell(snapshot, 1)?.value).toMatchObject({kind: "error", type: ErrorType.NA}); expect(cell(snapshot, 2)?.value).toBe(true);
      ownership(snapshot);
    });
  });
});

function cell(snapshot: Snapshot, row: number) {return snapshot.cell(sheetId, {row, col: 3});}
function ownership(snapshot: Snapshot) {
  expect(cell(snapshot, 0)?.spill).toEqual({kind: "anchor", width: 1, height: 3});
  for (const row of [1, 2]) expect(cell(snapshot, row)?.spill).toEqual({kind: "child", anchor: {row: 0, col: 3}});
}
function numbers(snapshot: Snapshot, values: number[]) {
  values.forEach((value, row) => expect(cell(snapshot, row)?.value).toEqual({kind: "number", value}));
  ownership(snapshot);
}
async function indexSources(write: Write) {
  await write(0, 0, "1"); await write(1, 0, "2"); await write(2, 0, "3");
  await write(0, 1, "10"); await write(1, 1, "20"); await write(2, 1, "30");
}
async function scenario(run: (write: Write, commit: Commit) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const commit: Commit = async (command, verify) => {
    const before = runtime.snapshot().document(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected spill lifecycle commit");
    verify?.(runtime.snapshot());
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); verify?.(runtime.snapshot());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected spill lifecycle reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); verify?.(loaded.runtime.snapshot());}
    finally {loaded.runtime.dispose();}
  };
  try {await run((row, col, input, verify) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}, verify), commit);}
  finally {runtime.dispose();}
}
