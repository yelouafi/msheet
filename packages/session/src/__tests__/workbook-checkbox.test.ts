import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookCheckboxReadModel } from "../workbook-checkbox";
const sheetId = "sheet-1", coord = {row: 0, col: 0};
async function fixture(onError: (error: unknown) => void = () => {}) {
  const session = createWorkbookSession({rows: 8, cols: 8}, onError);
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
it("selects the toggled checkbox with history but preserves navigation after queued toggles", async () => {
  const session = await fixture();
  try {
    session.goTo("D4");
    const before = session.snapshot();
    const command = getWorkbookCheckboxReadModel(before.workbook, sheetId, {row: 2, col: 0})!.toggleCommand;
    expect((await session.execute(command)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.selection.activeCell).toEqual({row: 2, col: 0});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo();
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo();
    expect(session.snapshot().selection).toEqual(after.selection);
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    const pending = session.execute(command);
    session.goTo("F6");
    expect((await pending).status).toBe("committed");
    expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
    expect(session.snapshot().workbook.cell(sheetId, command.coord)?.input).toBe("FALSE");
  } finally {session.dispose();}
});
it("toggles a hidden-sheet checkbox without attempting to activate its sheet", async () => {
  const errors: unknown[] = [];
  const session = await fixture(error => errors.push(error));
  try {
    const command = getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, coord)!.toggleCommand;
    expect((await session.execute({kind: "sheet.create", name: "Visible"})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setVisibility", sheetId, visibility: "hidden"})).status).toBe("committed");
    const before = session.snapshot();
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook.cell(sheetId, coord)?.input).toBe("TRUE");
    expect(errors).toEqual([]);
  } finally {session.dispose();}
});

it("sort by an adjacent key swaps booleans while A1 and A3 retain checkbox controls", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      ["TRUE", "3"], ["middle", "2"], ["FALSE", "1"], ["last", "4"],
    ].flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [0, 2].map(row => ({start: {row, col: 0}, end: {row, col: 0}})),
      condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const before = session.snapshot().workbook, rules = before.document().sheets[sheetId].dataValidationRules;
    expect(rules).toHaveLength(1);
    expect([0, 1, 2, 3].map(row => getWorkbookCheckboxReadModel(before, sheetId, {row, col: 0})?.state ?? null))
      .toEqual(["checked", null, "unchecked", null]);
    expect((await session.execute({kind: "range.sort", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}},
      hasHeaders: false, keys: [{kind: "value", col: 1, order: "asc"}]})).status).toBe("committed");
    const after = session.snapshot().workbook;
    expect(after.document().sheets[sheetId].dataValidationRules).toBe(rules);
    expect([0, 1, 2, 3].map(row => after.cell(sheetId, {row, col: 0})?.value)).toEqual([false, "middle", true, "last"]);
    expect([0, 1, 2, 3].map(row => {
      const model = getWorkbookCheckboxReadModel(after, sheetId, {row, col: 0});
      return model ? {coord: model.coord, state: model.state, value: model.value} : null;
    })).toEqual([
      {coord: {row: 0, col: 0}, state: "unchecked", value: false}, null,
      {coord: {row: 2, col: 0}, state: "checked", value: true}, null,
    ]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.document());
  } finally {session.dispose();}
});
