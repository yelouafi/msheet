import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationCommand, getWorkbookDataValidationReadModel} from "../workbook-data-validation";

const range = (row: number, end = row) => ({start: {row, col: 0}, end: {row: end, col: 0}});
const definition = {condition: {kind: "boolean" as const}, allowBlank: true, invalidBehavior: "reject" as const};

it("captures rule precedence and selection commands across worksheet navigation with exact undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 4)]});
  await session.execute(createWorkbookDataValidationCommand(session.snapshot(), definition));
  await session.execute(createWorkbookDataValidationCommand(session.snapshot(), {...definition, ranges: [range(0)], allowBlank: false}));
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0)]});
  const before = session.snapshot().workbook.document(), model = getWorkbookDataValidationReadModel(session.snapshot());
  expect(model.activeRule?.id).toBe(model.rules[1].id);
  expect(model.selectionRangeText).toBe("A1"); expect(model.clearSelected.enabled).toBe(true);
  expect(Object.isFrozen(model.rules[0].ranges)).toBe(true);
  await session.createSheet("Other");
  await session.execute(model.clearSelected.command);
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toMatchObject([{id: model.rules[0].id, ranges: [range(1, 4)]}]);
  expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).dataValidationRules).toEqual([]);
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(model.rules).toHaveLength(2);
  session.dispose();
});

it("owns draft definitions and disables protected and in-progress editing commands", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const draft = {...definition, condition: {kind: "list" as const, source: {kind: "literal" as const, values: ["A", "B"]}}};
  const command = createWorkbookDataValidationCommand(session.snapshot(), draft);
  draft.condition.source.values[0] = "changed";
  await session.execute(command);
  const model = getWorkbookDataValidationReadModel(session.snapshot());
  expect(model.activeRule?.condition).toMatchObject({source: {values: ["A", "B"]}});
  await session.execute(createWorkbookDataValidationCommand(session.snapshot(), {...definition, allowBlank: false}, model.activeRule!.id));
  expect(getWorkbookDataValidationReadModel(session.snapshot()).activeRule).toMatchObject({id: model.activeRule!.id, allowBlank: false});
  session.beginEdit("draft"); expect(getWorkbookDataValidationReadModel(session.snapshot()).enabled).toBe(false);
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  expect(getWorkbookDataValidationReadModel(session.snapshot()).clearSelected.enabled).toBe(false);
  expect((await session.execute(model.clearSelected.command)).status).toBe("rejected");
  session.dispose();
});
