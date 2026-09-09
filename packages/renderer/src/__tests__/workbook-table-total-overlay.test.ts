import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";

it("positions the active total picker in its pane and clips it away from scrollbars", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const tableId = Object.keys(session.snapshot().workbook.tables)[0];
  await session.execute({kind: "table.setTotalsVisible", tableId, visible: true});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  await session.selectCell(sheetId, {row: 3, col: 1});
  const viewport = {width: 600, height: 300, scrollLeft: 50, scrollTop: 12};
  const output = createWorkbookGridFrame(session.snapshot(), viewport), model = output.tableTotal!;
  expect(model.paneRect).toEqual({left: 100, top: 24, width: 438, height: 240});
  expect(model.buttonRect).toEqual({left: 51, top: 36, width: 22, height: 24});
  expect(model.readModel.tableId).toBe(tableId);
  expect(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollTop: 500}).tableTotal).toBeNull();
  await session.selectCell(sheetId, {row: 3, col: 0});
  const frozen = createWorkbookGridFrame(session.snapshot(), viewport).tableTotal!;
  expect(frozen.paneRect).toMatchObject({left: 0, width: 123});
  expect(frozen.buttonRect.left).toBe(101);
  session.beginEdit("draft"); expect(createWorkbookGridFrame(session.snapshot(), viewport).tableTotal).toBeNull();
  session.dispose();
});
