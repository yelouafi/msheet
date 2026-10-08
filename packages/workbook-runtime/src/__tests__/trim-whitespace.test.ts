import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 3}};
const trim = {kind: "cells.trimWhitespace" as const, sheetId, ranges: [range, range]};

it("trims ordinary spaces without reparsing text, changing formula results or losing metadata", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "  Tea   house  "}, {row: 0, col: 1, input: "  001  ", interpretation: "text"},
    {row: 0, col: 2, input: "  =A1  ", interpretation: "text"}, {row: 0, col: 3, input: '=\"  formula   text  \"'},
    {row: 1, col: 0, input: "   ", interpretation: "text"}, {row: 1, col: 1, input: "\tA\t\tB\u00a0C\nD", interpretation: "text"},
    {row: 1, col: 2, input: "42"}, {row: 5, col: 0, input: "=A1"},
  ]});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 0, note: {author: "A", text: "Keep"}}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bold: true}}]});
  const before = runtime.snapshot().document(), outcome = await runtime.execute(trim);
  expect(outcome.status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("Tea house");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "'001", value: "001", source: {kind: "text"}});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})).toMatchObject({input: "'=A1", value: "=A1", source: {kind: "text"}});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toBe("  formula   text  ");
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})).toMatchObject({value: null, note: {text: "Keep"}, format: {bold: true}});
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toBe("\tA\t\tB\u00a0C\nD");
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 42});
  expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toBe("Tea house");
  const after = runtime.snapshot().document(); expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  expect((await runtime.execute(trim)).status).toBe("unchanged");
  if (outcome.status !== "committed") throw new Error("Expected trim");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("routes planned edits through final validation and rolls back failed batches", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: " bad "}]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}});
  const before = runtime.snapshot();
  expect(await runtime.execute(trim)).toMatchObject({status: "rejected", code: "dataValidation"}); expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [trim, {kind: "dataValidation.remove", sheetId, ruleIds: ["rule-1"]}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("bad");
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: " again "}]});
  const state = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [trim, {kind: "sheet.delete", sheetId: "missing"}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(state);
});

it("honors cell protection and rejects malformed ranges and input interpretation", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: " protected "}]});
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const before = runtime.snapshot();
  expect(await runtime.execute(trim)).toMatchObject({status: "rejected", code: "worksheetProtected"}); expect(runtime.snapshot()).toBe(before);
  expect(await runtime.execute({...trim, ranges: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}]})).toMatchObject({status: "rejected", code: "invalidTrimWhitespace"});
  expect((await runtime.execute({...trim, ranges: []})).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "sheet.unprotect", sheetId});
  const unprotected = runtime.snapshot();
  expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "x", interpretation: "invalid" as "text"}]})).toMatchObject({status: "rejected", code: "invalidCellWrite"});
  expect(runtime.snapshot()).toBe(unprotected);
});

it("can replace a formula with identical-looking literal text and restore its calculation exactly", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "=1+2"}, {row: 0, col: 1, input: "=A1"},
  ]});
  const before = runtime.snapshot().document();
  const outcome = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1+2", interpretation: "text"}]});
  expect(outcome.status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toBe("=1+2");
  const after = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (outcome.status !== "committed") throw new Error("Expected text write");
  await runtime.restore(outcome.commit.history, "undo");
  expect(runtime.snapshot().document()).toEqual(before);
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 3});
  await runtime.restore(outcome.commit.history, "redo");
  expect(runtime.snapshot().document()).toEqual(after);
});
