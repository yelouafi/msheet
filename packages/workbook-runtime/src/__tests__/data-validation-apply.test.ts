import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 4, col: 0}};
const definition = {ranges: [range], condition: {kind: "boolean" as const}, allowBlank: true, invalidBehavior: "reject" as const};
it("rejects failed apply batches without clearing coverage or consuming an identity", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect((await runtime.execute({kind: "dataValidation.apply", sheetId, sourceRuleId: "missing", definition})).status).toBe("rejected");
  expect((await runtime.execute({kind: "dataValidation.apply", sheetId, sourceRuleId: "rule-1", definition: {...definition, ranges: [{start: {row: 1048576, col: 0}, end: {row: 1048576, col: 0}}]}})).status).toBe("rejected");
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "dataValidation.apply", sheetId, sourceRuleId: "rule-1", definition},
    {kind: "dataValidation.remove", sheetId, ruleIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect((await runtime.execute({kind: "dataValidation.apply", sheetId, sourceRuleId: "rule-1", definition})).status).toBe("committed");
  expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.map(rule => rule.id)).toEqual(["rule-2"]);
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  const protectedSnapshot = runtime.snapshot();
  expect((await runtime.execute({kind: "dataValidation.apply", sheetId, definition})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(protectedSnapshot);
});
