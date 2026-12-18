import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {resolveWorkbookChartDrag} from "../workbook-chart-drag";
it("converts zoomed drag deltas into durable anchors and enforces minimum resize dimensions", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 1,
    anchor: {cell: {row: 1, col: 1}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "column"}}});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
  const frame = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1000, scrollLeft: 0, scrollTop: 0});
  const moved = resolveWorkbookChartDrag(frame, "object-1", {mode: "move", handle: null, deltaX: 100, deltaY: 48})!;
  expect(moved.rect.left).toBe(frame.charts.objects[0].rect.left + 100);
  expect(moved.command.anchor.width).toBe(300); expect(moved.command.anchor.height).toBe(200);
  expect((await session.execute(moved.command)).status).toBe("committed");
  const after = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1000, scrollLeft: 0, scrollTop: 0});
  expect(after.charts.objects[0].rect).toEqual(moved.rect);
  expect(await session.execute(moved.command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const resized = resolveWorkbookChartDrag(after, "object-1", {mode: "resize", handle: "se", deltaX: -2000, deltaY: -2000})!;
  expect(resized.command.anchor.width).toBe(24); expect(resized.command.anchor.height).toBe(24);
  expect(resized.handles.find(handle => handle.handle === "se")?.rect.left).toBe(40);
  expect(resolveWorkbookChartDrag(after, "object-1", {mode: "move", handle: null, deltaX: NaN, deltaY: 0})).toBeNull();
  session.dispose();
});
