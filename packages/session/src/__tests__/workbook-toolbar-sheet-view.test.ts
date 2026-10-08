import { expect, it, vi } from "vitest";
import { createSelection } from "@msheet/core/selection";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import { createWorkbookSession, getWorkbookToolbarSheetViewReadModel } from "../runtime";

it("dispatches captured pane boundaries to their original sheet and restores them through history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", createSelection({row: 2, col: 4}));
  const model = getWorkbookToolbarSheetViewReadModel(session.snapshot());
  expect(model.freeze.options[3].enabled).toBe(false);
  expect(Object.isFrozen(model.freeze.options[0].command)).toBe(true);
  await session.createSheet("Second");
  expect((await session.execute(model.freeze.options[0].command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 2, frozenColumns: 4});
  expect(session.snapshot().workbook.sheet("sheet-2")).toMatchObject({frozenRows: 0, frozenColumns: 0});
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  await session.undo();
  expect(session.snapshot().workbook.sheet("sheet-1").frozenRows).toBe(0);
  await session.redo();
  session.activateSheet("sheet-1");
  const frozen = getWorkbookToolbarSheetViewReadModel(session.snapshot());
  expect(frozen.freeze).toMatchObject({hasFrozenPanes: true, options: [{active: true}, {active: false}, {active: false}, {enabled: true}]});
  expect((await session.execute(frozen.freeze.options[3].command)).status).toBe("committed");
  expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).freeze.hasFrozenPanes).toBe(false);
  expect(model.freeze.hasFrozenPanes).toBe(false);
  session.dispose();
});

it("reflects gridlines, one-axis presets and edit availability without mutating captured models", async () => {
  const session = createWorkbookSession({}, () => {});
  const model = getWorkbookToolbarSheetViewReadModel(session.snapshot());
  expect((await session.execute(model.gridlines.command)).status).toBe("committed");
  expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).gridlines.checked).toBe(false);
  expect(model.gridlines.checked).toBe(true);
  for (const index of [1, 2]) {
    expect((await session.execute(model.freeze.options[index].command)).status).toBe("committed");
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).freeze.options[index].active).toBe(true);
  }
  session.beginEdit("draft");
  const editing = getWorkbookToolbarSheetViewReadModel(session.snapshot());
  expect(editing.gridlines.enabled).toBe(false);
  expect(editing.freeze.options.every(option => !option.enabled)).toBe(true);
  session.dispose();
});

it("describes split preparation through an explicit unfreeze command", async () => {
  const session = createWorkbookSession({}, () => {});
  expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).split).toEqual({enabled: true, prepareCommand: null});
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
  const split = getWorkbookToolbarSheetViewReadModel(session.snapshot()).split;
  expect(split).toEqual({enabled: true, prepareCommand: {kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 0, cols: 0}});
  session.beginEdit("draft"); expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).split.enabled).toBe(false);
  session.cancelEdit(); await session.execute(split.prepareCommand!);
  session.beginEdit("draft"); expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).split).toEqual({enabled: true, prepareCommand: null});
  session.dispose();
});
