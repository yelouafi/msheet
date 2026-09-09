import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";
type Snapshot = ReturnType<WorkbookRuntime["snapshot"]>;
type Verify = (snapshot: Snapshot) => void;
type Commit = (command: WorkbookCommand, verify?: Verify) => Promise<void>;
type Write = (row: number, col: number, input: string, verify?: Verify) => Promise<void>;

it("spills lifted arithmetic results and preserves per-cell division errors", async () => {
  await scenario(async write => {
    await write(0, 0, "20"); await write(1, 0, "30"); await write(2, 0, "40");
    await write(0, 1, "10"); await write(1, 1, "0"); await write(2, 1, "5");
    await write(0, 3, "=A1:A3/B1:B3", snapshot => {
      expect(cell(snapshot, 0)?.value).toEqual({kind: "number", value: 2});
      expect(cell(snapshot, 1)?.value).toMatchObject({kind: "error", type: ErrorType.DIV0});
      expect(cell(snapshot, 2)?.value).toEqual({kind: "number", value: 8});
      ownership(snapshot);
    });
  });
});
it("spills lifted ROUND results and recalculates when source digits change", async () => {
  await scenario(async write => {
    await write(0, 0, "-5.4"); await write(1, 0, "3.14159"); await write(2, 0, "31415.92654");
    await write(0, 1, "0"); await write(1, 1, "2"); await write(2, 1, "-2");
    await write(0, 3, "=ROUND(A1:A3,B1:B3)", snapshot => numbers(snapshot, [-5, 3.14, 31400]));
    await write(1, 1, "1", snapshot => numbers(snapshot, [-5, 3.1, 31400]));
  });
});
it("spills lifted YEAR results and recalculates after source date edits", async () => {
  await scenario(async write => {
    await write(0, 0, "2024-01-02"); await write(1, 0, "2025-12-31"); await write(2, 0, "2026-07-04");
    await write(0, 3, "=YEAR(A1:A3)", snapshot => numbers(snapshot, [2024, 2025, 2026]));
    await write(2, 0, "2027-01-15", snapshot => numbers(snapshot, [2024, 2025, 2027]));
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
