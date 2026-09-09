import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {getWorkbookContextMenuTarget, getWorkbookContextMenuPlacement} from "../workbook-context-menu";
it("resolves header/body/keyboard anchors and clamps measured menus inside the viewport", async () => {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  const frame = createWorkbookGridFrame(session.snapshot(), {width: 500, height: 300, scrollLeft: 0, scrollTop: 0});
  expect(getWorkbookContextMenuTarget(frame, {x: 15, y: 65})?.target).toEqual({kind: "row", index: 1});
  expect(getWorkbookContextMenuTarget(frame, {x: 160, y: 10})?.target).toEqual({kind: "column", index: 1});
  expect(getWorkbookContextMenuTarget(frame, {x: 160, y: 65})?.target).toEqual({kind: "cell", row: 1, col: 1});
  expect(getWorkbookContextMenuTarget(frame, null)).toMatchObject({target: {kind: "selection"}, anchor: {x: 50, y: 48}});
  expect(getWorkbookContextMenuTarget(frame, {x: 499, y: 299})).toBeNull();
  expect(getWorkbookContextMenuPlacement(frame, {x: 490, y: 290}, {width: 240, height: 500})).toEqual({left: 256, top: 4, width: 240, maxHeight: 292});
  await session.execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 1, end: 4, collapsed: false});
  const outline = createWorkbookGridFrame(session.snapshot(), {width: 500, height: 300, scrollLeft: 0, scrollTop: 0});
  expect(getWorkbookContextMenuTarget(outline, {x: 5, y: 65})).toBeNull(); session.dispose();
});
