import {resolveWorkbookSlicerDrag} from "../workbook-slicer-drag";
import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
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

it("places and culls slicers before reading members, reuses semantic labels, and handles read failures", async () => {
  const session = await fixture(), snapshot = session.snapshot(), slicerMembers = vi.fn(snapshot.workbook.slicerMembers);
  const observed = {...snapshot, workbook: {...snapshot.workbook, slicerMembers}};
  const viewport = {width: 800, height: 450, scrollLeft: 0, scrollTop: 0};
  expect(createWorkbookGridFrame(observed, {...viewport, scrollTop: 1000}).slicers.objects).toHaveLength(0);
  expect(slicerMembers).not.toHaveBeenCalled();
  const first = createWorkbookGridFrame(observed, viewport).slicers.objects[0];
  expect(first.rect).toEqual({left: 300, top: 0, width: 200, height: 100});
  expect(first.members.map(member => member.label)).toEqual(["3", "7"]);
  expect(createWorkbookGridFrame(observed, viewport).slicers.objects[0].members).toBe(first.members);
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
  const zoomedFrame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(zoomedFrame.slicers.objects).toHaveLength(1);
  expect(zoomedFrame.slicers.objects[0].rect).toEqual({left: 600, top: 0, width: 400, height: 200});
  expect(zoomedFrame.slicers.objects[0].members.map(member => member.label)).toEqual(["3", "7"]);
  expect(slicerMembers).toHaveBeenCalledTimes(1);
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 100});
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 4});
  expect(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 90, scrollTop: 80}).slicers.objects[0].rect).toEqual(first.rect);
  const failed = {...snapshot, workbook: {...snapshot.workbook, slicerMembers: () => {throw new Error("Read budget");}}};
  const failedFrame = createWorkbookGridFrame(failed, viewport);
  expect(failedFrame.slicers.objects[0].readError).toBe("Read budget");
  const placement = resolveWorkbookSlicerDrag(failedFrame, "object-1", {mode: "move", handle: null, deltaX: 20, deltaY: 24});
  expect(placement?.command.kind).toBe("session.setSlicerAnchor");
  expect(failedFrame.slicers.objects[0].deleteCommand).not.toBeNull();
  session.dispose();
});

it("assigns a common stacking order to charts and slicers, including equal authored indices", async () => {
  const session = await fixture();
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100}, chart: {type: "column"}}});
  const viewport = {width: 800, height: 450, scrollLeft: 0, scrollTop: 0};
  let frame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(frame.slicers.objects[0].zIndex).toBeLessThan(frame.charts.objects[0].zIndex);
  const object = session.snapshot().workbook.object("object-1")!;
  await session.execute({kind: "slicer.setPresentation", objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, anchor: object.anchor, zIndex: 20, presentation: "list"}});
  frame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(frame.slicers.objects[0].zIndex).toBeGreaterThan(frame.charts.objects[0].zIndex);
  expect(session.snapshot().workbook.object("object-1")?.zIndex).toBe(20);
  session.dispose();
});
