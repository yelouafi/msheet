import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../workbook-interaction";
const sheetId = "sheet-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.formatSelection({bold: true});
  return {session, controller, dispose: () => {controller.dispose(); session.dispose();}};
}
it("paints a drag once even when release precedes the initial selection continuation", async () => {
  const f = await fixture(); expect(f.controller.startFormatPainting()).toBeNull();
  const begin = f.controller.beginCellPointer(1, sheetId, {row: 3, col: 3});
  const move = f.controller.moveCellPointer(1, sheetId, {row: 4, col: 4});
  const finish = f.controller.finishCellPointer(1);
  expect(f.controller.endCellPointer(1, true)).toBe(false);
  await begin; await move; expect((await finish)?.status).toBe("committed");
  expect(f.session.snapshot().workbook.cell(sheetId, {row: 4, col: 4})?.format?.bold).toBe(true);
  expect(f.session.snapshot().formatPainter).toBeNull();
  const document = f.session.snapshot().workbook.document();
  expect(await f.controller.finishCellPointer(1)).toBeNull(); expect(f.session.snapshot().workbook.document()).toEqual(document);
  await f.session.undo(); expect(f.session.snapshot().workbook.cell(sheetId, {row: 4, col: 4})?.format?.bold).toBeUndefined(); f.dispose();
});
it("cancels a lost stroke without painting and cancels the armed painter with Escape", async () => {
  const f = await fixture(); f.controller.startFormatPainting();
  await f.controller.beginCellPointer(1, sheetId, {row: 3, col: 3});
  expect(f.controller.endCellPointer(1, true)).toBe(true);
  expect(await f.controller.finishCellPointer(1)).toBeNull();
  expect(f.session.snapshot().formatPainter).not.toBeNull();
  expect(f.session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})).toBeUndefined();
  await f.controller.handleGridKey({key: "Escape"}); expect(f.session.snapshot().formatPainter).toBeNull(); f.dispose();
});
it("does not paint after newer navigation or controller teardown invalidates a released stroke", async () => {
  for (const teardown of [false, true]) {
    const f = await fixture(); f.controller.startFormatPainting();
    const begin = f.controller.beginCellPointer(1, sheetId, {row: 3, col: 3});
    const finish = f.controller.finishCellPointer(1);
    if (teardown) f.controller.dispose(); else f.session.selectCell(sheetId, {row: 7, col: 7});
    await begin; expect(await finish).toBeNull();
    expect(f.session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})).toBeUndefined(); f.dispose();
  }
});

it("keeps the painter armed after a protected destination rejects and accepts the next stroke", async () => {
  const f = await fixture(); f.controller.startFormatPainting();
  await f.session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  await f.controller.beginCellPointer(1, sheetId, {row: 3, col: 3});
  expect((await f.controller.finishCellPointer(1))?.status).toBe("rejected");
  expect(f.controller.getState().cellSelectionPointerId).toBeNull(); expect(f.session.snapshot().formatPainter).not.toBeNull();
  await f.session.execute({kind: "sheet.unprotect", sheetId});
  await f.controller.beginCellPointer(2, sheetId, {row: 4, col: 4});
  expect((await f.controller.finishCellPointer(2))?.status).toBe("committed");
  expect(f.session.snapshot().workbook.cell(sheetId, {row: 4, col: 4})?.format?.bold).toBe(true);
  expect(f.session.snapshot().formatPainter).toBeNull(); f.dispose();
});
