import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("clears a range through the document API", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "10");
    await f.write(0, 1, "20");

    await f.commit({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]});

    expect((f.value(0, 0) ?? null)).toBeNull();
    expect((f.value(0, 1) ?? null)).toBeNull();
  } finally {f.runtime.dispose();}
});

it("applies formatting to explicit coordinates", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "text");

    await f.commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
      verticalAlign: "bottom",
      wrapStyle: "clip",
    }}]});

    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
      verticalAlign: "bottom",
      wrapStyle: "clip",
    });
  } finally {f.runtime.dispose();}
});

it("trims and clears font family formatting", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "text");

    await f.commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      bold: true,
      fontFamily: "  Georgia, serif  ",
    }}]});
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toMatchObject({
      bold: true,
      fontFamily: "Georgia, serif",
    });

    await f.commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      fontFamily: undefined,
    }}]});
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toMatchObject({
      bold: true,
    });
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format?.fontFamily).toBeUndefined();
  } finally {f.runtime.dispose();}
});

it("clamps and clears font size formatting", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "text");

    await f.commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      fontSize: 5.2,
    }}]});
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format?.fontSize).toBe(6);

    await f.commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      fontSize: 99,
    }}]});
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format?.fontSize).toBe(72);

    await f.commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      fontSize: undefined,
    }}]});
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format?.fontSize).toBeUndefined();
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
