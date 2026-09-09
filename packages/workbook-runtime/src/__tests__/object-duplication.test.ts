import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", anchor = {cell: {row: 8, col: 4}, offsetX: 2, offsetY: 3, width: 320, height: 180};
const chart = (zIndex: number) => ({kind: "chart.create" as const, definition: {sheetId, name: "Sales", zIndex, anchor, chart: {type: "column" as const}}});
it("duplicates charts and images with exact history, detached content and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    expect((await runtime.execute(chart(2))).status).toBe("committed");
    expect((await runtime.execute({kind: "image.create", definition: {sheetId, name: "Logo", zIndex: 5, anchor,
      image: {contentType: "image/png", data: "AQ==", title: "Logo image"}}})).status).toBe("committed");
    for (const [id, copiedId, zIndex] of [["object-1", "object-3", 6], ["object-2", "object-4", 7]] as const) {
      const before = runtime.snapshot().document(), source = before.sheetObjects[id];
      const result = await runtime.execute({kind: "object.duplicate", objectId: id});
      if (result.status !== "committed") throw new Error(`Expected commit: ${JSON.stringify(result)}`);
      const after = runtime.snapshot().document();
      expect(after.sheetObjects[copiedId]).toEqual({...source, id: copiedId, name: `${source.name} Copy`, zIndex,
        anchor: {...anchor, offsetX: 26, offsetY: 27}});
      expect(before.sheetObjects[copiedId]).toBeUndefined();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
it("rejects duplication at the stacking limit without consuming an ID and recovers after removal", async () => {
  const source = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    expect((await source.execute(chart(Number.MAX_SAFE_INTEGER))).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(source.snapshot().document())), loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    const runtime = loaded.runtime;
    try {
      for (const command of [{kind: "object.duplicate", objectId: "object-1"}, chart(Number.MAX_SAFE_INTEGER + 1),
        {kind: "chart.update", objectId: "object-1", definition: chart(Number.MAX_SAFE_INTEGER + 1).definition}] as const) {
        expect((await runtime.execute(command)).status).toBe("rejected"); expect(runtime.snapshot().document()).toEqual(document);
      }
      expect((await runtime.execute({kind: "chart.delete", objectIds: ["object-1"]})).status).toBe("committed");
      expect((await runtime.execute(chart(1))).status).toBe("committed");
      expect(runtime.snapshot().object("object-2")).toMatchObject({zIndex: 1});
      const saved = runtime.snapshot().document(), restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(saved)), {}, () => {});
      expect(restored.status).toBe("loaded");
      if (restored.status === "loaded") {expect(restored.runtime.snapshot().document()).toEqual(saved); restored.runtime.dispose();}
    } finally {runtime.dispose();}
  } finally {source.dispose();}
});
it("duplicates a selected slicer without copying its filter ownership", async () => {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
    expect((await runtime.execute({kind: "pivot.create", sheetId, name: "Report", anchor: {row: 20, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect((await runtime.execute({kind: "slicer.create", definition: {sheetId, name: "Amounts", zIndex: 1, anchor,
      slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: []})).status).toBe("committed");
    const before = runtime.snapshot().document();
    expect((await runtime.execute({kind: "object.duplicate", objectId: "object-1"})).status).toBe("committed");
    const after = runtime.snapshot().document();
    expect(after.sheetObjects["object-2"]).toMatchObject({name: "Amounts Copy", slicer: {pivotTableIds: ["pivot-1"]}});
    expect(after.sheetObjects["object-2"]).not.toHaveProperty("slicer.selectedMemberKeys");
    expect(after.sheetObjects["object-1"]).toEqual(before.sheetObjects["object-1"]);
    expect(after.pivotTables).toEqual(before.pivotTables); expect(after.results.pivots).toEqual(before.results.pivots);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("rejects missing objects, protected duplication and exhausted allocation without publication", async () => {
  const source = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    expect((await source.execute(chart(1))).status).toBe("committed");
    const before = source.snapshot().document();
    expect(await source.execute({kind: "object.duplicate", objectId: "missing"})).toMatchObject({status: "rejected", code: "missingObject"});
    expect(source.snapshot().document()).toEqual(before);
    const protectedResult = await source.execute({kind: "sheet.protect", sheetId,
      definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
    expect(protectedResult.status).toBe("committed");
    const protectedDocument = source.snapshot().document();
    expect(await source.execute({kind: "object.duplicate", objectId: "object-1"})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(source.snapshot().document()).toEqual(protectedDocument);
    const id = `object-${Number.MAX_SAFE_INTEGER - 1}`;
    const document = JSON.parse(JSON.stringify(before).replaceAll('"object-1"', JSON.stringify(id)));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(await loaded.runtime.execute({kind: "object.duplicate", objectId: id})).toMatchObject({status: "rejected", code: "identityExhausted"});
      expect(loaded.runtime.snapshot().document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});
