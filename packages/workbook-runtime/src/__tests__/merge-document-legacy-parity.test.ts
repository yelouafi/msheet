import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

import {cellKey} from "@msheet/core/cell-address";

it("merges a range by keeping the top-left cell and discarding covered cells", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "keep");
    await f.write(0, 1, "discard");
    await f.write(1, 0, "discard too");

    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "all", coveredContent: "discard"});

    expect(result).toMatchObject({status: "committed"});
    expect(f.runtime.snapshot().document().sheets[sheetId].merges[cellKey(0, 0)]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
    expect(f.authored(0, 0)).toMatchObject({content: {kind: "literal", input: "keep"}});
    expect(f.authored(0, 1)).toBeUndefined();
    expect(f.authored(1, 0)).toBeUndefined();
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toBeUndefined();
  } finally {f.runtime.dispose();}
});

it("merges selected rows horizontally while keeping each row anchor", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "keep top");
    await f.write(0, 1, "discard top");
    await f.write(1, 0, "keep bottom");
    await f.write(1, 1, "discard bottom");

    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "horizontal", coveredContent: "discard"});

    expect(result).toMatchObject({status: "committed"});
    expect(f.runtime.snapshot().document().sheets[sheetId].merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      [cellKey(1, 0)]: {
        start: { row: 1, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
    expect(f.authored(0, 0)).toMatchObject({content: {kind: "literal", input: "keep top"}});
    expect(f.authored(1, 0)).toMatchObject({content: {kind: "literal", input: "keep bottom"}});
    expect(f.authored(0, 1)).toBeUndefined();
    expect(f.authored(1, 1)).toBeUndefined();
  } finally {f.runtime.dispose();}
});

it("merges selected columns vertically while keeping each column anchor", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "keep left");
    await f.write(1, 0, "discard left");
    await f.write(0, 1, "keep right");
    await f.write(1, 1, "discard right");

    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "vertical", coveredContent: "discard"});

    expect(result).toMatchObject({status: "committed"});
    expect(f.runtime.snapshot().document().sheets[sheetId].merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 0 },
      },
      [cellKey(0, 1)]: {
        start: { row: 0, col: 1 },
        end: { row: 1, col: 1 },
      },
    });
    expect(f.authored(0, 0)).toMatchObject({content: {kind: "literal", input: "keep left"}});
    expect(f.authored(0, 1)).toMatchObject({content: {kind: "literal", input: "keep right"}});
    expect(f.authored(1, 0)).toBeUndefined();
    expect(f.authored(1, 1)).toBeUndefined();
  } finally {f.runtime.dispose();}
});

it("rejects merges that overlap an existing merged region", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "all", coveredContent: "discard"});

    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 1, col: 1 }, end: { row: 2, col: 2 }}, mode: "all", coveredContent: "discard"});

    expect(result).toMatchObject({status: "rejected", code: "invalidMerge", message: "Merge overlaps an existing merge."});
  } finally {f.runtime.dispose();}
});

it("allows horizontal merges to reuse exact existing row merges", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 0, col: 1 }}, mode: "all", coveredContent: "discard"});

    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "horizontal", coveredContent: "discard"});

    expect(result).toMatchObject({status: "committed"});
    expect(f.runtime.snapshot().document().sheets[sheetId].merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      [cellKey(1, 0)]: {
        start: { row: 1, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
  } finally {f.runtime.dispose();}
});

it("rejects horizontal merges that conflict with an existing vertical merge", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}, mode: "all", coveredContent: "discard"});

    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "horizontal", coveredContent: "discard"});

    expect(result).toMatchObject({status: "rejected", code: "invalidMerge", message: "Merge overlaps an existing merge."});
  } finally {f.runtime.dispose();}
});

it("rejects horizontal merges for single-column selections", async () => {
  const f = fixture();
  try {
    const result = await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}, mode: "horizontal", coveredContent: "discard"});

    expect(result).toMatchObject({status: "rejected", code: "invalidMerge", message: "Merge requires more than one cell per target."});
  } finally {f.runtime.dispose();}
});

it("splits merged regions and preserves the anchor cell", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "keep");
    await f.commit({kind: "cells.merge", sheetId, range: {start: { row: 0, col: 0 }, end: { row: 1, col: 1 }}, mode: "all", coveredContent: "discard"});

    expect(await f.commit({kind: "cells.unmerge", sheetId, range: {start: { row: 1, col: 1 }, end: { row: 1, col: 1 }}})).toMatchObject({status: "committed"});

    expect(f.runtime.snapshot().document().sheets[sheetId].merges).toEqual({});
    expect(f.authored(0, 0)).toMatchObject({content: {kind: "literal", input: "keep"}});
    expect(f.runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toBeUndefined();
  } finally {f.runtime.dispose();}
});


function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    if (result.status !== "committed") {expect(runtime.snapshot()).toBe(before); return result;}
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime);} finally {loaded.dispose();}
    return result;
  }
  return {authored: (row: number, col: number) => runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === row && cell.col === col)?.data, get runtime() {return runtime;}, commit,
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
