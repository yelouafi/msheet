import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Painter routing must not load the legacy workbook");});
vi.mock("@msheet/session", () => {throw Error("Painter routing must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookInteractionController} from "../index";

let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
const sheetId = "sheet-1";
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  controller = new WorkbookInteractionController(session, error => {throw error;});
});
afterEach(() => {controller.dispose(); session.dispose();});
function routing(target: "grid" | "editor") {
  expect(controller.getState()).toEqual({keyboardTarget: target, formulaReferencePointerId: null, cellSelectionPointerId: null});
}
async function handled(result: ReturnType<WorkbookInteractionController["handleGridKey"]>) {
  expect(result).not.toBeNull(); return await result;
}

it("paints a dragged destination once and cancels an armed painter with Escape", async () => {
  await session.pasteText("Source A\tSource B");
  session.goTo("A1"); await session.formatSelection({bold: true});
  session.goTo("B1"); await session.formatSelection({bgColor: "#ffee88"});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 3, col: 3, input: "Keep A"}, {row: 3, col: 4, input: "Keep B"},
  ]});
  session.goTo("A1:B1"); controller.startFormatPainting();
  expect(session.snapshot().formatPainter).not.toBeNull(); routing("grid");
  const before = session.snapshot();
  await controller.beginCellPointer(1, sheetId, {row: 3, col: 3});
  await controller.moveCellPointer(1, sheetId, {row: 4, col: 6});
  expect((await controller.finishCellPointer(1))?.status).toBe("committed");
  routing("grid"); expect(session.snapshot().formatPainter).toBeNull();
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})).toMatchObject({input: "Keep A", format: {bold: true}});
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 4})).toMatchObject({input: "Keep B", format: {bgColor: "#ffee88"}});
  expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 5})?.format?.bold).toBe(true);
  expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 6})?.format?.bgColor).toBe("#ffee88");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  const after = session.snapshot(); await controller.finishCellPointer(1);
  expect(session.snapshot().workbook).toBe(after.workbook); expect(session.snapshot().history).toEqual(after.history);
  session.goTo("A1:B1"); controller.startFormatPainting();
  await handled(controller.handleGridKey({key: "Escape"})); routing("grid");
  expect(session.snapshot().formatPainter).toBeNull();
});
it("keeps the painter armed when a destination rejects the write", async () => {
  await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [{kind: "items", id: "filter", fieldId: "region", mode: "exclude", items: []}],
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const region = session.snapshot().workbook.pivotReports()[0].range!;
  const source = {row: region.end.row + 2, col: region.end.col + 2};
  await session.execute({kind: "cells.write", sheetId, writes: [{...source, input: "Source"}]});
  await session.selectCell(sheetId, source); await session.formatSelection({bold: true}); controller.startFormatPainting();
  const allowed = session.snapshot(), value = allowed.workbook.cell(sheetId, region.start)?.value;
  await controller.beginCellPointer(1, sheetId, region.start);
  expect((await controller.finishCellPointer(1))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, region.start)?.value).toEqual(value);
  expect(session.snapshot().workbook.cell(sheetId, region.start)?.format?.bold).toBe(true);
  expect(session.snapshot().formatPainter).toBeNull();
  expect(session.snapshot().workbook.document().results.pivots).toEqual(allowed.workbook.document().results.pivots);
  expect(session.snapshot().workbook.document().pivotTables).toEqual(allowed.workbook.document().pivotTables);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(allowed.workbook.document());
  await session.selectCell(sheetId, source); controller.startFormatPainting();
  expect((await session.execute({kind: "sheet.protect", sheetId, definition: {
    permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS},
  }})).status).toBe("committed");
  const before = session.snapshot(); await controller.beginCellPointer(2, sheetId, region.start);
  expect((await controller.finishCellPointer(2))?.status).toBe("rejected");
  expect(session.snapshot().formatPainter).toBe(before.formatPainter); routing("grid");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  await handled(controller.handleGridKey({key: "Escape"})); routing("grid");
  expect(session.snapshot().formatPainter).toBeNull();
});
