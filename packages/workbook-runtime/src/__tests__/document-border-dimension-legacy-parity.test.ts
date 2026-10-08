import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

import {getCellBorderStyle} from "@msheet/core/borders";
import {MIN_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";

it("applies individual border patches in a single pass", async () => {
  const f = fixture();
  try {
    // Legacy owner omission writes both in-grid contributors in start/end order.
    await f.commit({kind: "cells.borders", sheetId, writes: [
      {row: 0, col: 0, side: "top", style: {color: "#ff0000", width: 3, lineStyle: "solid"}},
      {row: 0, col: 1, side: "right", style: {color: "#111827", width: 1, lineStyle: "solid"}},
      {row: 0, col: 2, side: "left", style: {color: "#111827", width: 1, lineStyle: "solid"}},
      {row: 0, col: 1, side: "bottom", style: {color: "#111827", width: 1, lineStyle: "solid"}},
      {row: 1, col: 1, side: "top", style: {color: "#111827", width: 1, lineStyle: "solid"}},
    ]});
    const borderEdges = f.runtime.snapshot().document().sheets[sheetId].borderEdges;
    expect(getCellBorderStyle(borderEdges, 0, 0, "top")).toMatchObject({color: "#ff0000", width: 3});
    expect(getCellBorderStyle(borderEdges, 0, 1, "right")).toMatchObject({color: "#111827", width: 1});
    expect(getCellBorderStyle(borderEdges, 0, 1, "bottom")).toMatchObject({color: "#111827", width: 1});
  } finally {f.runtime.dispose();}
});

it("keeps shared seam patches separate for each owner", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "cells.borders", sheetId, writes: [
      {row: 0, col: 0, side: "right", style: {color: "#111827", width: 1, lineStyle: "solid"}},
      {row: 0, col: 1, side: "left", style: {color: "#ff0000", width: 3, lineStyle: "dashed"}},
    ]});
    const borderEdges = f.runtime.snapshot().document().sheets[sheetId].borderEdges;
    expect(getCellBorderStyle(borderEdges, 0, 0, "right")).toMatchObject({color: "#111827", width: 1, lineStyle: "solid"});
    expect(getCellBorderStyle(borderEdges, 0, 1, "left")).toMatchObject({color: "#ff0000", width: 3, lineStyle: "dashed"});
  } finally {f.runtime.dispose();}
});

it("updates row heights and column widths", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: 120}]});
    await f.commit({kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 2, size: 44}]});
    await f.commit({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: null}, {index: 2, size: 12}]});
    expect(f.runtime.snapshot().document().sheets[sheetId].columnWidths[1]).toBeUndefined();
    expect(f.runtime.snapshot().document().sheets[sheetId].columnWidths[2]).toBe(30);
    expect(f.runtime.snapshot().document().sheets[sheetId].rowHeights[2]).toBe(44);
  } finally {f.runtime.dispose();}
});

it("clamps row heights to the minimum", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 2, size: MIN_ROW_HEIGHT - 5}]});
    expect(f.runtime.snapshot().document().sheets[sheetId].rowHeights[2]).toBe(MIN_ROW_HEIGHT);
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
