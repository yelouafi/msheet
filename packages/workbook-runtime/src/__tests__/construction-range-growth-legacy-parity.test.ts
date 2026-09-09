import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", sourceRange = {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, target = {row: 6, col: 1};
it("publishes grid growth cell content and both copied rule stores in one commit", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [sourceRange],
      condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [sourceRange], allowBlank: true,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["yes", "no"]}}}})).status).toBe("committed");
    const before = runtime.snapshot(), publications: unknown[] = [], unsubscribe = runtime.subscribe(() => {
      const snapshot = runtime.snapshot();
      publications.push({revision: snapshot.revision, sheet: snapshot.sheet(sheetId), cell: snapshot.cell(sheetId, target)});
    });
    let result;
    try {
      result = await runtime.execute({kind: "workbook.batch", commands: [
        {kind: "range.copy", sourceSheetId: sheetId, sourceRange, targetSheetId: sheetId, targetStart: target},
        {kind: "cells.write", sheetId, writes: [{...target, input: "yes"}]},
      ]});
    } finally {unsubscribe();}
    expect(result.status).toBe("committed");
    expect(publications).toHaveLength(1);
    expect(publications[0]).toMatchObject({revision: before.revision + 1, cell: {input: "yes", value: "yes"}, sheet: {rows: 7, columns: 4,
      conditionalFormats: [{ranges: [sourceRange]}, {ranges: [{start: target, end: target}]}],
      dataValidationRules: [{ranges: [sourceRange]}, {ranges: [{start: target, end: target}]}]}});
    if (result.status !== "committed") throw new Error("Expected atomic growth");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("rejects the nonexistent start owner of the top perimeter before publishing borders", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), before = runtime.snapshot().document(), observe = vi.fn(), unsubscribe = runtime.subscribe(observe);
  try {
    // h:0:0/start denotes the bottom border of the nonexistent row -1 cell.
    expect((await runtime.execute({kind: "cells.borders", sheetId, writes: [{row: -1, col: 0, side: "bottom",
      style: {color: "#111827", lineStyle: "solid", width: 1}}]})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before); expect(observe).not.toHaveBeenCalled();
    expect((await runtime.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "top",
      style: {color: "#111827", lineStyle: "solid", width: 1}}]})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).borderEdges["h:0:0"]).toMatchObject({end: {order: 1, style: {color: "#111827"}}});
  } finally {unsubscribe(); runtime.dispose();}
});
