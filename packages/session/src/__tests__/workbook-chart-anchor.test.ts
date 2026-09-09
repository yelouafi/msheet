import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
it("updates only chart placement, owns queued anchors, and rejects stale gestures", async () => {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {}), sheetId = "sheet-1";
  const anchor = {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 300, height: 200};
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Preserved", zIndex: 3, anchor,
    chart: {type: "line", title: "Title", axes: {primaryValue: {minimum: 0}}, style: {palette: ["#abcdef"]}}}});
  const before = session.snapshot().workbook.document(), object = session.snapshot().workbook.object("object-1");
  const command = {kind: "session.setChartAnchor" as const, objectId: "object-1", sheetId, expectedRevision: session.snapshot().workbook.revision,
    anchor: {...anchor, cell: {row: 5, col: 5}, width: 500}};
  const pending = session.execute(command); command.anchor.width = 999;
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.object("object-1")).toEqual({...object, anchor: {...anchor, cell: {row: 5, col: 5}, width: 500}});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  const fresh = {...command, expectedRevision: session.snapshot().workbook.revision}; session.beginEdit("draft");
  expect(await session.execute(fresh)).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "chart.delete", objectIds: ["object-1"]});
  expect(await session.execute({...fresh, expectedRevision: session.snapshot().workbook.revision})).toMatchObject({status: "rejected", code: "staleChart"});
  session.dispose();
});
