import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
it("rejects unsafe reserved IDs for every original owner family with valid relabeling controls", async () => {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Amounts", start: {row: 0, col: 0}, end: {row: 1, col: 0}})).status).toBe("committed");
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}],
      condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 3, col: 1}, end: {row: 3, col: 1}}],
      condition: {kind: "list", source: {kind: "literal", values: ["yes", "no"]}}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", sheetId, name: "Report", anchor: {row: 10, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 20, col: 4}, offsetX: 0, offsetY: 0, width: 320, height: 180}, chart: {type: "column"}}})).status).toBe("committed");
    const before = runtime.snapshot().document(), serialized = JSON.stringify(before);
    // Replace exact JSON keys and values together so rejection cannot come from a
    // dangling owner reference. rule-1 and rule-2 cover CF and DV independently.
    for (const id of ["sheet-1", "table-1", "rule-1", "rule-2", "pivot-1", "object-1"]) {
      for (const suffix of ["8", String(Number.MAX_SAFE_INTEGER - 1), String(Number.MAX_SAFE_INTEGER), "9007199254740992", "999999999999999999999999999999"]) {
        const replacement = id.replace(/\d+$/, suffix);
        const document = JSON.parse(serialized.replaceAll(JSON.stringify(id), JSON.stringify(replacement)));
        const loaded = loadWorkbookRuntime(document, {}, () => {});
        if (suffix === "8" || suffix === String(Number.MAX_SAFE_INTEGER - 1)) {
          expect(loaded.status, `${id}: ${JSON.stringify(loaded)}`).toBe("loaded");
          if (loaded.status === "loaded") {
            expect(loaded.runtime.snapshot().document()).toEqual(document);
            loaded.runtime.dispose();
          }
        } else expect(loaded, id).toMatchObject({status: "rejected", code: "invalidDocument"});
        expect(runtime.snapshot().document()).toEqual(before);
      }
    }
  } finally {runtime.dispose();}
});
