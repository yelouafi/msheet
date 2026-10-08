import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookRangeCopySource} from "../index";
const id = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
it("pastes the captured value after edits, including back over the original coordinate", async () => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Before"}]});
  const source = runtime.snapshot().captureRange(id, range);
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "After"}]});
  const before = runtime.snapshot();
  const result = await runtime.execute({kind: "range.paste", source, targetSheetId: id, targetStart: range.start});
  expect(result.status).toBe("committed");
  expect(runtime.snapshot().cell(id, range.start)?.value).toBe("Before");
  if (result.status !== "committed") throw new Error("Expected paste");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.execute({kind: "range.paste", source, targetSheetId: id, targetStart: {row: 1, col: 0}});
  expect(runtime.snapshot().cell(id, {row: 1, col: 0})?.value).toBe("Before");
});
it("reserves captured rule and border identities safely after undo rewinds the workbook counters", async () => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const authored = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "TRUE"}]},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [range], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}},
    {kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}]},
  ]});
  if (authored.status !== "committed") throw new Error("Expected fixture");
  const source = runtime.snapshot().captureRange(id, range);
  await runtime.restore(authored.commit.history, "undo");
  const before = runtime.snapshot();
  const pasted = await runtime.execute({kind: "range.paste", source, targetSheetId: id, targetStart: {row: 2, col: 2}});
  expect(pasted.status).toBe("committed");
  const sheet = runtime.snapshot().document().sheets[id];
  expect(sheet.dataValidationRules?.[0].id).toBe("rule-2");
  expect(sheet.borderEdges["v:3:2"].start?.style.color).toBe("#ff0000");
  expect(runtime.snapshot().cell(id, {row: 2, col: 2})?.value).toBe(true);
  if (pasted.status !== "committed") throw new Error("Expected paste");
  await runtime.restore(pasted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
});
it("pastes after the source worksheet is deleted and rejects forged capture tokens atomically", async () => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Source"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Retained"}]});
  const source = runtime.snapshot().captureRange("sheet-2", range);
  await runtime.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  expect((await runtime.execute({kind: "range.paste", source, targetSheetId: id, targetStart: range.start})).status).toBe("committed");
  expect(runtime.snapshot().cell(id, range.start)?.value).toBe("Retained");
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "Temporary"}]},
    {kind: "range.paste", source: JSON.parse(JSON.stringify(source)) as WorkbookRangeCopySource, targetSheetId: id, targetStart: range.start},
  ]})).toMatchObject({status: "rejected", code: "invalidRangeCopy"});
  expect(runtime.snapshot()).toBe(before);
});
