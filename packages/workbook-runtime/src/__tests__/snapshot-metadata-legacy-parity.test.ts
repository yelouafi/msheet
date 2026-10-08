import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("stores per-sheet gridline visibility and preserves it in snapshots and copies", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect(runtime.snapshot().sheet(sheetId).showGridlines).toBe(true);
    expect((await runtime.execute({kind: "sheet.setGridlines", sheetId, visible: false})).status).toBe("committed");
    const beforeNoop = runtime.snapshot();
    expect((await runtime.execute({kind: "sheet.setGridlines", sheetId, visible: false})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(beforeNoop);
    expect(runtime.snapshot().sheet(sheetId).showGridlines).toBe(false);
    const checkpoint = runtime.snapshot().document();
    expect(checkpoint.sheets[sheetId].showGridlines).toBe(false);
    const copy = await runtime.execute({kind: "sheet.duplicate", sheetId, beforeSheetId: null});
    expect(copy.status).toBe("committed");
    if (copy.status !== "committed") throw Error(JSON.stringify(copy));
    expect(runtime.snapshot().sheet("sheet-2").showGridlines).toBe(false);
    const shown = await runtime.execute({kind: "sheet.setGridlines", sheetId, visible: true});
    expect(shown.status).toBe("committed");
    if (shown.status !== "committed") throw Error(JSON.stringify(shown));
    expect((await runtime.restore(shown.commit.history, "undo")).status).toBe("committed");
    expect((await runtime.restore(copy.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(checkpoint);
    expect(runtime.snapshot().sheet(sheetId).showGridlines).toBe(false);
    expect(runtime.snapshot().document().sheets["missing-sheet"]?.showGridlines ?? null).toBeNull();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(checkpoint)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(checkpoint);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("creates isolated document snapshots and restores engine-issued checkpoints", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+1"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), checkpoint = snapshot.document();
    const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    expect(edit.status).toBe("committed");
    if (edit.status !== "committed") throw Error(JSON.stringify(edit));
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(checkpoint.sheets[sheetId].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({input: "2"});
    expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 3});
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(checkpoint);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("2");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toEqual({bold: true});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 3});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(checkpoint)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(checkpoint);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
