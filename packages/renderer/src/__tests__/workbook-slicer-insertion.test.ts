import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookSlicerInsertionViewModel} from "../workbook-slicer-insertion";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
async function fixture() {
  const runtime = createWorkbookSession({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  return runtime;
}

it("places slicers beside reports and avoids existing sheet objects", async () => {
  const session = await fixture(); session.activateSheet("sheet-2");
  const first = createWorkbookSlicerInsertionViewModel(session.snapshot(), "pivot-1");
  expect(first.fields[0].command?.definition.anchor.cell).toEqual({row: 0, col: 2});
  expect(first.fields[0].command?.definition.anchor).toMatchObject({width: 230, height: 260, offsetX: 16, offsetY: 12});
  await session.execute(first.fields[0].command!);
  await session.execute(createWorkbookSlicerInsertionViewModel(session.snapshot(), "pivot-1").fields[0].command!);
  const objects = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1200, scrollLeft: 0, scrollTop: 0}).slicers.objects;
  expect(objects).toHaveLength(2);
  const [a, b] = objects.map(object => object.rect);
  expect(a.left + a.width <= b.left || b.left + b.width <= a.left || a.top + a.height <= b.top || b.top + b.height <= a.top).toBe(true);
  expect(objects[1].selected).toBe(true); session.dispose();
});
