import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", cell = {row: 0, col: 0}, ranges = [{start: cell, end: cell}];
const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{...cell, input}]});
it("publishes rejected-edit feedback without changing workbook or history and keeps the draft", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"}, errorMessage: {title: "Boolean only", message: "Use the checkbox"}}});
  const before = session.snapshot();
  session.beginEdit("bad"); expect((await session.commitEdit())?.status).toBe("rejected");
  const failed = session.snapshot();
  expect(failed.validationFeedback).toMatchObject({kind: "error", issue: {constraint: "boolean", message: {title: "Boolean only", message: "Use the checkbox"}}});
  expect(failed.editing).toMatchObject({input: "bad", status: "editing"});
  expect(failed.workbook).toBe(before.workbook); expect(failed.history).toEqual(before.history);
  session.clearValidationFeedback(failed.validationFeedback!.id);
  expect(session.snapshot().validationFeedback).toBeNull(); expect(session.snapshot().workbook).toBe(before.workbook);
  expect(failed.validationFeedback).not.toBeNull();
  session.dispose();
});
it("warns on accepted and unchanged writes, ignores stale dismissal, and clears on undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "warn", condition: {kind: "list", source: {kind: "literal", values: ["A"]}}}});
  expect((await session.execute(write("B"))).status).toBe("committed");
  const first = session.snapshot().validationFeedback!;
  expect(first).toMatchObject({kind: "warning", issue: {constraint: "list"}});
  const history = session.snapshot().history;
  expect((await session.execute(write("B"))).status).toBe("unchanged");
  const second = session.snapshot().validationFeedback!; expect(second.id).not.toBe(first.id);
  session.clearValidationFeedback(first.id); expect(session.snapshot().validationFeedback).toBe(second);
  expect(session.snapshot().history).toEqual(history);
  await session.undo(); expect(session.snapshot().validationFeedback).toBeNull();
  expect(session.snapshot().workbook.cell(sheetId, cell)).toBeUndefined();
  session.dispose();
});
it("describes rejected candidate rules and prioritizes errors over warnings in a mixed batch", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const before = session.snapshot().workbook;
  const result = await session.execute({kind: "workbook.batch", commands: [
    {kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "warn", condition: {kind: "boolean"}}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 5}}}},
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "bad"}, {row: 1, col: 0, input: "2"}]},
  ]});
  expect(result.status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {row: 1, constraint: "wholeNumber"}});
  expect(before.sheet(sheetId).dataValidationRules).toHaveLength(0);
  session.dispose();
});
it("does not surface permissive rule violations and clears feedback on a new command", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "allow", condition: {kind: "boolean"}}});
  await session.execute(write("bad")); expect(session.snapshot().validationFeedback).toBeNull();
  await session.execute({kind: "dataValidation.apply", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "warn", condition: {kind: "boolean"}}});
  await session.execute(write("another")); expect(session.snapshot().validationFeedback).not.toBeNull();
  await session.execute({kind: "workbook.rememberColor", color: "#ff0000"}); expect(session.snapshot().validationFeedback).toBeNull();
  session.dispose();
});
