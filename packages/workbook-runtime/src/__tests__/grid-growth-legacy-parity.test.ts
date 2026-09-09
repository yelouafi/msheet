import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("expands grid size without shrinking and includes config in snapshots", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    const original = runtime.snapshot();
    expect(original.document().defaultGrid).toEqual({rows: 20, cols: 10});
    expect((await runtime.execute({kind: "workbook.ensureGrid", rows: 12, cols: 8})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(original);
    expect(runtime.snapshot().document().defaultGrid).toEqual({rows: 20, cols: 10});
    const first = await runtime.execute({kind: "workbook.ensureGrid", rows: 25, cols: 12});
    expect(first.status).toBe("committed");
    if (first.status !== "committed") throw Error(JSON.stringify(first));
    const checkpoint = runtime.snapshot().document();
    expect(checkpoint.defaultGrid).toEqual({rows: 25, cols: 12});
    expect((await runtime.restore(first.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(original.document());
    expect((await runtime.restore(first.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(checkpoint);
    const second = await runtime.execute({kind: "workbook.ensureGrid", rows: 30, cols: 15});
    expect(second.status).toBe("committed");
    if (second.status !== "committed") throw Error(JSON.stringify(second));
    expect((await runtime.restore(second.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(checkpoint);
    expect(runtime.snapshot().document().defaultGrid).toEqual({rows: 25, cols: 12});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(checkpoint)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(checkpoint);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("expands one worksheet grid without changing sibling worksheet ranges", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), targetSheetId = "sheet-1", siblingSheetId = "sheet-2";
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    expect(runtime.snapshot().sheet(targetSheetId)).toMatchObject({rows: 20, columns: 10});
    expect(runtime.snapshot().sheet(siblingSheetId)).toMatchObject({rows: 20, columns: 10});
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "sheet.ensureGrid", sheetId: targetSheetId, rows: 200, cols: 15});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect(after.document().defaultGrid).toEqual({rows: 200, cols: 15});
    expect(after.sheet(targetSheetId)).toMatchObject({rows: 200, columns: 15});
    expect(after.sheet(siblingSheetId)).toMatchObject({rows: 20, columns: 10});
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().sheet(targetSheetId)).toMatchObject({rows: 200, columns: 15});
      expect(loaded.runtime.snapshot().sheet(siblingSheetId)).toMatchObject({rows: 20, columns: 10});
      expect(loaded.runtime.snapshot().document()).toEqual(after.document());
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
