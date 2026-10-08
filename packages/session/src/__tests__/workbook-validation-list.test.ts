import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookValidationControlReadModel} from "../workbook-validation-list";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const sheetId = "sheet-1", cell = {row: 0, col: 0}, range = {start: cell, end: cell};
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: true, invalidBehavior: "allow",
    condition: {kind: "list", source: {kind: "literal", values: ["Red", "Blue"]}}, inputMessage: {message: "Choose a color"}}});
  return session;
}
it("captures choices and revalidates queued source changes even for permissive rules", async () => {
  const session = await fixture(), model = getWorkbookValidationControlReadModel(session.snapshot())!;
  expect(model.inputMessage?.message).toBe("Choose a color"); expect(model.enabled).toBe(true);
  const before = session.snapshot().workbook.document();
  expect((await session.execute(model.options[0].command)).status).toBe("committed");
  expect(getWorkbookValidationControlReadModel(session.snapshot())?.options[0].selected).toBe(true);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  const updated = session.execute({kind: "dataValidation.update", sheetId, ruleId: model.ruleId,
    definition: {ranges: [range], allowBlank: true, invalidBehavior: "allow", condition: {kind: "list", source: {kind: "literal", values: ["Green"]}}}});
  const stale = session.execute(model.options[0].command);
  expect((await updated).status).toBe("committed"); expect(await stale).toMatchObject({status: "rejected", code: "staleValidation"});
  expect(session.snapshot().workbook.cell(sheetId, cell)).toBeUndefined();
  expect(model.options.map(option => option.value)).toEqual(["Red", "Blue"]);
  session.dispose();
});
it("keeps captured cell ownership across navigation and rejects stale rules and editor races", async () => {
  const session = await fixture(), model = getWorkbookValidationControlReadModel(session.snapshot())!;
  await session.createSheet("Other");
  await session.execute(model.options[1].command);
  expect(session.snapshot().workbook.cell(sheetId, cell)?.input).toBe("Blue");
  expect(session.snapshot().workbook.cell("sheet-2", cell)).toBeUndefined();
  session.activateSheet(sheetId);
  session.beginEdit("draft"); expect(getWorkbookValidationControlReadModel(session.snapshot())).toBeNull();
  expect(await session.execute(model.options[0].command)).toMatchObject({status: "rejected", code: "editing"});
  expect(session.snapshot().editing?.input).toBe("draft"); session.cancelEdit();
  await session.execute({kind: "dataValidation.remove", sheetId, ruleIds: [model.ruleId]});
  expect(await session.execute(model.options[0].command)).toMatchObject({status: "rejected", code: "staleValidation"});
  session.dispose();
});
it("uses merge anchors and disables protected choices while preserving unlocked-cell access", async () => {
  const session = await fixture();
  await session.execute({kind: "cells.merge", sheetId, range: {start: cell, end: {row: 1, col: 1}}, mode: "all", coveredContent: "discard"});
  session.select(sheetId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  const model = getWorkbookValidationControlReadModel(session.snapshot())!;
  expect(model.cell).toEqual(cell); expect(model.bounds.bottomRight).toEqual({row: 1, col: 1});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  expect(getWorkbookValidationControlReadModel(session.snapshot())?.enabled).toBe(false);
  expect((await session.execute(model.options[0].command)).status).toBe("rejected");
  await session.execute({kind: "sheet.unprotect", sheetId});
  await session.execute({kind: "cells.format", sheetId, writes: [{...cell, format: {locked: false}}]});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  expect(getWorkbookValidationControlReadModel(session.snapshot())?.enabled).toBe(true);
  expect((await session.execute(model.options[0].command)).status).toBe("committed");
  session.dispose();
});

it("provides non-list input help with rule precedence, merge ownership and snapshot stability", async () => {
  const session = await fixture();
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 5}},
    inputMessage: {title: "Quantity", message: "Enter a whole number above five"}}});
  const before = session.snapshot(), model = getWorkbookValidationControlReadModel(before)!;
  expect(model).toMatchObject({kind: "inputHelp", inputMessage: {title: "Quantity"}, options: []});
  expect(getWorkbookValidationControlReadModel(before)).toBe(model);
  await session.execute({kind: "cells.merge", sheetId, range: {start: cell, end: {row: 1, col: 1}}, mode: "all", coveredContent: "discard"});
  session.select(sheetId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  expect(getWorkbookValidationControlReadModel(session.snapshot())?.cell).toEqual(cell);
  session.beginEdit("6"); expect(getWorkbookValidationControlReadModel(session.snapshot())).toBeNull(); session.cancelEdit();
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: true,
    invalidBehavior: "allow", condition: {kind: "boolean"}}});
  expect(getWorkbookValidationControlReadModel(session.snapshot())).toBeNull();
  expect(getWorkbookValidationControlReadModel(before)).toBe(model);
  expect(model.inputMessage?.message).toBe("Enter a whole number above five");
  session.dispose();
});
