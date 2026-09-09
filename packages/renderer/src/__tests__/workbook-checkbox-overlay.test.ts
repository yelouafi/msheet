import { expect, it } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridWindowInput } from "../workbook-grid-window";
import { createWorkbookCheckboxOverlays } from "../workbook-checkbox-overlay";
import { buildGridRenderTransaction } from "../transaction";
const sheetId = "sheet-1", cell = {row: 0, col: 0};
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: cell, end: cell}],
    condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
  return session;
}
it("places a merged checkbox in its frozen pane and exposes an executable session command", async () => {
  const session = await fixture();
  await session.execute({kind: "cells.merge", sheetId, range: {start: cell, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 2});
  const snapshot = session.snapshot(), input = createWorkbookGridWindowInput(snapshot);
  const transaction = buildGridRenderTransaction({...input, viewport: {width: 700, height: 300, scrollLeft: 200, scrollTop: 100}});
  const overlays = createWorkbookCheckboxOverlays(snapshot, input.layout, transaction);
  expect(overlays).toHaveLength(1);
  expect(overlays[0].paneId).toBe("corner");
  expect(overlays[0].buttonRect.left).toBe((input.layout.columnBoundaries[2] - overlays[0].buttonRect.width) / 2);
  expect(Object.isFrozen(overlays[0].readModel.toggleCommand)).toBe(true);
  expect((await session.execute(overlays[0].readModel.toggleCommand)).status).toBe("committed");
  session.beginEdit();
  expect(createWorkbookCheckboxOverlays(session.snapshot(), input.layout, transaction)).toEqual([]);
  expect(createWorkbookCheckboxOverlays(snapshot, input.layout, transaction)).toEqual(overlays);
  session.dispose();
});
it("places independently visible copies in split panes and excludes offscreen controls", async () => {
  const session = await fixture(), snapshot = session.snapshot(), input = createWorkbookGridWindowInput(snapshot);
  const viewport = {width: 700, height: 300, scrollLeft: 0, scrollTop: 0};
  const splitPane = {activePaneId: "right" as const, preference: {verticalRatio: 0.5}, scrolls: {
    left: {scrollLeft: 0, scrollTop: 0}, right: {scrollLeft: 0, scrollTop: 0}}};
  const transaction = buildGridRenderTransaction({...input, viewport, splitPane});
  const overlays = createWorkbookCheckboxOverlays(snapshot, input.layout, transaction);
  expect(overlays.map(model => model.paneId).sort()).toEqual(["split:left", "split:right"]);
  expect(new Set(overlays.map(model => model.id)).size).toBe(2);
  expect(overlays[0].buttonRect).toEqual(overlays[1].buttonRect);
  expect(overlays[0].paneRect.left).not.toBe(overlays[1].paneRect.left);
  const scrolled = buildGridRenderTransaction({...input, viewport: {...viewport, scrollTop: 100}});
  expect(createWorkbookCheckboxOverlays(snapshot, input.layout, scrolled)).toEqual([]);
  session.dispose();
});
