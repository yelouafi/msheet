import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
it("requires an exact deleted-range marker before retaining a missing validation source", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), before = runtime.snapshot().document(), observe = vi.fn();
  const unsubscribe = runtime.subscribe(observe);
  const source = {kind: "range" as const, sheetId: "missing-sheet", range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}};
  const definition = {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {kind: "list" as const, source}, allowBlank: true, invalidBehavior: "reject" as const};
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before); expect(observe).not.toHaveBeenCalled();
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...definition,
      condition: {...definition.condition, source: {...source, broken: {code: "deletedRange"}}}}})).status).toBe("committed");
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(saved.sheets[sheetId].dataValidationRules[0].id).toBe("rule-1");
    const loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(saved); loaded.runtime.dispose();}
    for (const broken of [{code: "bogus"}, "deletedRange", {code: "deletedRange", extra: true}, undefined]) {
      const document = JSON.parse(JSON.stringify(saved)), retainedSource = document.sheets[sheetId].dataValidationRules[0].condition.source;
      if (broken === undefined) delete retainedSource.broken; else retainedSource.broken = broken;
      expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      const command = {kind: "dataValidation.update", sheetId, ruleId: "rule-1",
        definition: {...definition, condition: {...definition.condition, source: retainedSource}}} as WorkbookCommand;
      expect((await runtime.execute(command)).status).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(saved);
    }
  } finally {unsubscribe(); runtime.dispose();}
});
it("preflights slicer anchors before consuming a sheet-object identity", async () => {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    const values = [["Region", "Product", "Sales"], ["East", "Tea", "10"], ["West", "Coffee", "20"]];
    await runtime.execute({kind: "cells.write", sheetId,
      writes: values.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    expect((await runtime.execute({kind: "pivot.create", sheetId, name: "Sales report", anchor: {row: 10, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "product", "sales"]},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
        measures: [{id: "sales", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const definition = {sheetId, name: "Region", zIndex: 0,
      anchor: {cell: {row: 60, col: 4}, offsetX: 0, offsetY: 0, width: 200, height: 120},
      slicer: {sourceId: "pivot-source-1", fieldId: "region", pivotTableIds: ["pivot-1"], presentation: "list" as const}};
    const before = runtime.snapshot().document(), observe = vi.fn(), unsubscribe = runtime.subscribe(observe);
    try {
      expect((await runtime.execute({kind: "slicer.create", definition})).status).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before); expect(observe).not.toHaveBeenCalled();
      expect((await runtime.execute({kind: "slicer.create", definition: {...definition, anchor: {...definition.anchor, cell: {row: 4, col: 4}}}})).status).toBe("committed");
      expect(runtime.snapshot().object("object-1")).toMatchObject({kind: "slicer", anchor: {cell: {row: 4, col: 4}}});
      const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(saved); loaded.runtime.dispose();}
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});
