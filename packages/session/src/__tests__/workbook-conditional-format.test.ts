import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookConditionalFormatCommand, getWorkbookConditionalFormatReadModel, parseWorkbookConditionalFormatRanges} from "../workbook-conditional-format";

it("captures worksheet ownership, rule order and selection clearing with exact undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});
  const command = createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#ff0000"}});
  expect((await session.execute(command)).status).toBe("committed");
  expect((await session.execute(getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].duplicateCommand)).status).toBe("committed");
  const before = session.snapshot().workbook.document(), model = getWorkbookConditionalFormatReadModel(session.snapshot());
  expect(model.rules).toHaveLength(2); expect(model.selectionRangeText).toBe("A1:A3");
  expect(model.rules[0].moveUpCommand).toBeNull(); expect(model.rules[1].moveDownCommand).toBeNull();
  expect(Object.isFrozen(model.rules[0].rule)).toBe(true);
  await session.createSheet("Other");
  expect((await session.execute(model.rules[0].moveDownCommand!)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats![0].id).toBe(model.rules[1].rule.id);
  expect((await session.execute(model.clearSelected.command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats).toHaveLength(0);
  await session.undo(); await session.undo(); await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(model.rules).toHaveLength(2);
  session.dispose();
});
it("parses locale separators within worksheet-space bounds and disables management while editing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
  expect(parseWorkbookConditionalFormatRanges(session.snapshot(), "A1; B2")).toHaveLength(2);
  expect(parseWorkbookConditionalFormatRanges(session.snapshot(), "A11")).toEqual([{start: {row: 10, col: 0}, end: {row: 10, col: 0}}]);
  expect(parseWorkbookConditionalFormatRanges(session.snapshot(), "A1048577")).toBeNull();
  expect(parseWorkbookConditionalFormatRanges(session.snapshot(), "Other!A1")).toBeNull();
  const model = getWorkbookConditionalFormatReadModel(session.snapshot());
  expect(model.clearAll.enabled).toBe(false); expect(model.clearSelected.enabled).toBe(false);
  session.beginEdit("draft");
  expect(getWorkbookConditionalFormatReadModel(session.snapshot()).enabled).toBe(false);
  session.dispose();
});

it("disables protected formatting commands and clears only the captured part of a rule", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {
    ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
    condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true},
  }));
  const before = session.snapshot().workbook.document(), model = getWorkbookConditionalFormatReadModel(session.snapshot());
  expect(model.clearSelected.enabled).toBe(true);
  await session.execute(model.clearSelected.command);
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats![0].ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 2, col: 0}}]);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  const protectedModel = getWorkbookConditionalFormatReadModel(session.snapshot());
  expect(protectedModel.enabled).toBe(false); expect(protectedModel.clearAll.enabled).toBe(false);
  expect((await session.execute(model.clearAll.command)).status).toBe("rejected");
  session.dispose();
});
