import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it("refreshes compiled programs between edits, removals and history restoration", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const sheetId = "sheet-1";
  const write = (col: number, input: string) => runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
  const values = () => [0, 1, 2].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value);
  const numbers = (...values: number[]) => values.map(value => ({kind: "number", value}));
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["2", "=A1+1", "=B1*2"].map((input, col) => ({row: 0, col, input}))})).status).toBe("committed");
    expect(values()).toEqual(numbers(2, 3, 6));
    expect((await write(1, "=A1+10")).status).toBe("committed");
    expect(values()).toEqual(numbers(2, 12, 24));
    const before = runtime.snapshot().document();
    const removal = await write(1, "7");
    expect(removal.status).toBe("committed");
    if (removal.status !== "committed") throw Error("Expected formula removal");
    const after = runtime.snapshot().document();
    expect(values()).toEqual(numbers(2, 7, 14));
    await runtime.restore(removal.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(removal.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    expect((await write(0, "3")).status).toBe("committed");
    expect(values()).toEqual(numbers(3, 7, 14));
    expect((await write(1, "=A1*5")).status).toBe("committed");
    expect(values()).toEqual(numbers(3, 15, 30));
  } finally {runtime.dispose();}
});
