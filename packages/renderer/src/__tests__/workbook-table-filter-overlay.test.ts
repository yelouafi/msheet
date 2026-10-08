import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
it.each(["table", "range"] as const)("places %s filter buttons in frozen and scrolled panes and removes offscreen headers", async kind => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  if (kind === "table") await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  else await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "region"}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {}});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  const viewport = {width: 600, height: 300, scrollLeft: 50, scrollTop: 240};
  const buttons = createWorkbookGridFrame(session.snapshot(), viewport).tableFilters;
  expect(buttons).toHaveLength(2);
  expect(buttons[0].paneRect).toMatchObject({left: 0, top: 0, width: 100, height: 24});
  expect(buttons[1].buttonRect).toEqual({left: 31, top: 3, width: 18, height: 18});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 0, cols: 0});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).tableFilters).toEqual([]);
  session.dispose();
});
