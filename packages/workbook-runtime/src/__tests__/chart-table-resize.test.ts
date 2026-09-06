import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
it("removes retired table columns from chart sources without widening empty selections", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 2}});
  const columns = runtime.snapshot().document().tables["table-1"].columns;
  const first = columns[0].id, last = columns[2].id;
  for (const columnIds of [[last, first], [last], undefined]) {
    expect((await runtime.execute({kind: "chart.create", definition: {
      sheetId, name: "Chart", anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 300, height: 200}, zIndex: 0,
      chart: {title: "Keep title", source: {kind: "table", tableId: "table-1", orientation: "columns", ...(columnIds ? {columnIds} : {})}},
    }})).status).toBe("committed");
  }
  const before = runtime.snapshot().document();
  const resized = await runtime.execute({kind: "table.resizeColumns", tableId: "table-1", columns: 2, totalsContentPolicy: "reject"});
  expect(resized.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"].chart?.source).toMatchObject({columnIds: [first]});
  expect(after.sheetObjects["object-2"].chart?.source).toMatchObject({columnIds: []});
  expect(after.sheetObjects["object-3"]).toEqual(before.sheetObjects["object-3"]);
  expect(after.sheetObjects["object-1"].chart?.title).toBe("Keep title");
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (resized.status !== "committed") throw new Error("Expected resize");
  await runtime.restore(resized.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(resized.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const snapshot = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "table.resizeColumns", tableId: "table-1", columns: 1, totalsContentPolicy: "reject"},
    {kind: "chart.delete", objectIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(snapshot);
});
