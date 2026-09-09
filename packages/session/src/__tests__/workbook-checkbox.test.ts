import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookCheckboxReadModel } from "../workbook-checkbox";
const sheetId = "sheet-1", coord = {row: 0, col: 0};
async function fixture() {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: coord, end: {row: 3, col: 0}}], condition: {kind: "boolean"}, invalidBehavior: "reject", allowBlank: true,
  }})).status).toBe("committed");
  return session;
}
it("toggles against execution-time values and restores exact state through history", async () => {
  const session = await fixture(), before = session.snapshot();
  const model = getWorkbookCheckboxReadModel(before.workbook, sheetId, coord)!;
  expect(model).toMatchObject({state: "blank", value: null});
  const outcomes = await Promise.all([session.execute(model.toggleCommand), session.execute(model.toggleCommand)]);
  expect(outcomes.map(outcome => outcome.status)).toEqual(["committed", "committed"]);
  expect(getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)?.state).toBe("unchecked");
  await session.undo(); expect(getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)?.state).toBe("checked");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(getWorkbookCheckboxReadModel(before.workbook, sheetId, coord)).toEqual(model);
  expect(Object.isFrozen(model.toggleCommand.coord)).toBe(true);
  session.dispose();
});
it("rejects stale rule descriptors and formula-valued checkboxes", async () => {
  const session = await fixture();
  const model = getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)!;
  await session.execute({kind: "dataValidation.remove", sheetId, ruleIds: [model.ruleId]});
  await session.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "=1=1"}]});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: coord, end: coord}], condition: {kind: "boolean"}, invalidBehavior: "reject", allowBlank: true}});
  const formula = session.snapshot();
  expect(getWorkbookCheckboxReadModel(formula.workbook, sheetId, coord)?.state).toBe("invalid");
  expect(await session.execute(getWorkbookCheckboxReadModel(formula.workbook, sheetId, coord)!.toggleCommand)).toMatchObject({status: "rejected", code: "notCheckbox"});
  expect(session.snapshot().workbook).toBe(formula.workbook);
  await session.execute({kind: "dataValidation.remove", sheetId, ruleIds: [getWorkbookCheckboxReadModel(formula.workbook, sheetId, coord)!.ruleId]});
  expect(getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)).toBeNull();
  expect(await session.execute(model.toggleCommand)).toMatchObject({status: "rejected", code: "notCheckbox"});
  expect(getWorkbookCheckboxReadModel(formula.workbook, "missing", coord)).toBeNull();
  session.dispose();
});
it("honors the latest overlapping rule and supports localized boolean writes", async () => {
  const session = await fixture();
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const model = getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)!;
  const outcome = await session.execute(model.toggleCommand);
  expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
  expect(getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)?.state).toBe("checked");
  await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: coord, end: coord}], condition: {kind: "list", source: {kind: "literal", values: ["Yes", "No"]}}, invalidBehavior: "reject", allowBlank: true,
  }});
  expect(getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)).toBeNull();
  expect(await session.execute(model.toggleCommand)).toMatchObject({status: "rejected", code: "notCheckbox"});
  session.dispose();
});
it("preserves protected cells and history when a toggle is rejected", async () => {
  const { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } = await import("@msheet/core/protection");
  const session = await fixture();
  const command = getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)!.toggleCommand;
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const before = session.snapshot();
  expect((await session.execute(command)).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  session.dispose();
});
