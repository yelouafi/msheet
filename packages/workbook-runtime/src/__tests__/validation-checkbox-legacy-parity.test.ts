import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("preserves original checkbox validation through clearing batches row insertion and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  const sheetId = "sheet-1";
  const write = (row: number, input: string) => runtime.execute({kind: "cells.write", sheetId, writes: [{row, col: 1, input}]});
  try {
    for (const [row, input] of ["maybe", "TRUE", "FALSE"].entries()) expect((await write(row, input)).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 1}, end: {row: 3, col: 1}}], condition: {kind: "boolean"},
      presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    expect(runtime.snapshot().dataValidation(sheetId, {row: 1, col: 1})?.rule).toMatchObject({
      id: "rule-1", condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true,
    });
    const beforeInvalid = runtime.snapshot();
    expect(await write(0, "maybe")).toMatchObject({status: "rejected", code: "dataValidation", validation: [{behavior: "reject"}]});
    expect(runtime.snapshot()).toBe(beforeInvalid);
    expect((await write(3, "")).status).toBe("unchanged");
    expect((await write(0, "FALSE")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("FALSE");
    expect((await write(3, "TRUE")).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.clearContent", sheetId,
      ranges: [{start: {row: 3, col: 1}, end: {row: 3, col: 1}}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.input ?? "").toBe("");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value ?? null).toBeNull();
    const beforeBatch = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 1, input: "TRUE"}, {row: 2, col: 1, input: "not-a-boolean"},
    ]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(beforeBatch);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("TRUE");
    const inserted = await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(inserted.status).toBe("committed");
    const rules = [{id: "rule-1", condition: {kind: "boolean"}, presentation: {kind: "checkbox"},
      ranges: [{start: {row: 1, col: 1}, end: {row: 4, col: 1}}]}];
    expect(runtime.snapshot().dataValidation(sheetId, {row: 1, col: 1})?.rule).toMatchObject(rules[0]);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.sheets[sheetId].dataValidationRules).toMatchObject(rules);
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected checkbox rule reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 1, input: "bad"}]}))
        .toMatchObject({status: "rejected", code: "dataValidation"});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 1, input: "TRUE"}]})).status).toBe("committed");
    } finally {loaded.runtime.dispose();}
    if (inserted.status !== "committed") throw new Error("Expected row insertion");
    expect((await runtime.restore(inserted.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(beforeBatch.document());
    expect((await runtime.restore(inserted.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
