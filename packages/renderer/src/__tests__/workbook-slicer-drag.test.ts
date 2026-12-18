import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {resolveWorkbookSlicerDrag} from "../workbook-slicer-drag";
async function fixture() {
  const runtime = createWorkbookSession({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"]}}})).status).toBe("committed");
  return runtime;
}
it("converts zoomed drag deltas into durable anchors and enforces minimum resize dimensions", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
  const frame = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1000, scrollLeft: 0, scrollTop: 0});
  const moved = resolveWorkbookSlicerDrag(frame, "object-1", {mode: "move", handle: null, deltaX: 100, deltaY: 48})!;
  expect(moved.rect.left).toBe(frame.slicers.objects[0].rect.left + 100);
  expect(moved.command.anchor.width).toBe(200); expect(moved.command.anchor.height).toBe(100);
  expect((await session.execute(moved.command)).status).toBe("committed");
  const after = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1000, scrollLeft: 0, scrollTop: 0});
  expect(after.slicers.objects[0].rect).toEqual(moved.rect);
  expect(await session.execute(moved.command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const resized = resolveWorkbookSlicerDrag(after, "object-1", {mode: "resize", handle: "se", deltaX: -2000, deltaY: -2000})!;
  expect(resized.command.anchor.width).toBe(24); expect(resized.command.anchor.height).toBe(24);
  expect(resized.handles.find(handle => handle.handle === "se")?.rect.left).toBe(40);
  expect(resolveWorkbookSlicerDrag(after, "object-1", {mode: "move", handle: null, deltaX: NaN, deltaY: 0})).toBeNull();
  session.dispose();
});
