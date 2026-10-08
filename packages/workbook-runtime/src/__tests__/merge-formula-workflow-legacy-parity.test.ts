import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";

it("keeps single-cell refs tied to their original covered cells after merge", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "5");
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "all", coveredContent: "discard"});
    await f.write(0, 2, "=B1");

    expect((f.value(0, 2) ?? null)).toBeNull();
  } finally {f.runtime.dispose();}
});

it("treats covered cells as empty in ranges while keeping anchor cells visible", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "5");
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "all", coveredContent: "discard"});
    await f.write(0, 2, "=SUM(A1:B2)");
    await f.write(1, 2, "=SUM(B1:B2)");

    expect((f.value(0, 2) ?? null)).toBe(5);
    expect((f.value(1, 2) ?? null)).toBe(0);
  } finally {f.runtime.dispose();}
});

it("recalculates formulas against discarded covered cells when merging", async () => {
  const f = fixture();
  try {
    await f.write(0, 1, "7");
    await f.write(0, 2, "=B1");
    expect((f.value(0, 2) ?? null)).toBe(7);

    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "all", coveredContent: "discard"});

    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.input).toBe("=B1");
    expect((f.value(0, 2) ?? null)).toBeNull();
  } finally {f.runtime.dispose();}
});

it("treats covered cells from horizontal merges as empty while keeping row anchors visible", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "5");
    await f.write(1, 0, "7");
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "horizontal", coveredContent: "discard"});
    await f.write(0, 2, "=SUM(A1:B2)");
    await f.write(1, 2, "=SUM(B1:B2)");

    expect((f.value(0, 2) ?? null)).toBe(12);
    expect((f.value(1, 2) ?? null)).toBe(0);
  } finally {f.runtime.dispose();}
});
it("builds a small budget sheet and keeps totals consistent", async () => {
  const f = fixture();
  try {

    await f.write(0, 0, "Rent");
    await f.write(0, 1, "1200");
    await f.write(1, 0, "Food");
    await f.write(1, 1, "400");
    await f.write(2, 0, "Transport");
    await f.write(2, 1, "150");
    await f.write(3, 0, "Total");
    await f.write(3, 1, "=SUM(B1:B3)");

    expect((f.value(3, 1) ?? null)).toBe(1750);

    await f.write(1, 1, "500");
    expect((f.value(3, 1) ?? null)).toBe(1850);
  } finally {f.runtime.dispose();}
});

it("notifies listeners on document changes", async () => {
  const f = fixture();
  try {
    let count = 0;
    f.runtime.subscribe(() => count++);
    expect((await f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "hello"}]})).status).toBe("committed");
    expect(count).toBeGreaterThan(0);
  } finally {f.runtime.dispose();}
});

it("unsubscribes listeners correctly", async () => {
  const f = fixture();
  try {
    let count = 0;
    const unsubscribe = f.runtime.subscribe(() => count++);
    expect((await f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "hello"}]})).status).toBe("committed");
    const afterFirst = count;
    unsubscribe();
    expect((await f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "world"}]})).status).toBe("committed");
    expect(count).toBe(afterFirst);
  } finally {f.runtime.dispose();}
});

function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime);} finally {loaded.dispose();}
  }
  return {get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (let row = 0; row < 4; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}
