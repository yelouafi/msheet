import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
it("rejects overflowing duplicate offsets before allocation and recovers the next object ID", async () => {
  const source = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), sheetId = "sheet-1";
  const anchor = {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 200, height: 120};
  const definition = {sheetId, name: "Chart", zIndex: 1, anchor, chart: {type: "column" as const}};
  try {
    expect((await source.execute({kind: "chart.create", definition})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(source.snapshot().document()));
    document.sheetObjects["object-1"].anchor.offsetX = Number.MAX_SAFE_INTEGER - 12;
    document.sheetObjects["object-1"].anchor.offsetY = Number.MAX_SAFE_INTEGER - 12;
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    const runtime = loaded.runtime;
    try {
      expect((await runtime.execute({kind: "object.duplicate", objectId: "object-1"})).status).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(document);
      expect((await runtime.execute({kind: "chart.update", objectId: "object-1", definition})).status).toBe("committed");
      expect((await runtime.execute({kind: "object.duplicate", objectId: "object-1"})).status).toBe("committed");
      expect(runtime.snapshot().object("object-2")).toMatchObject({anchor: {offsetX: 24, offsetY: 24}});
      const after = runtime.snapshot().document(), restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      expect(restored.status).toBe("loaded");
      if (restored.status === "loaded") {expect(restored.runtime.snapshot().document()).toEqual(after); restored.runtime.dispose();}
    } finally {runtime.dispose();}
  } finally {source.dispose();}
});
