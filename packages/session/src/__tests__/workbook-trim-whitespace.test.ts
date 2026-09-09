import {createWorkbookPivotInsertion} from "../workbook-pivot-insertion";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTrimWhitespaceReadModel} from "../workbook-trim-whitespace";
const id = "sheet-1";
it("trims overlapping areas once, preserves literal types and restores exact history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 0, col: 0, input: "  tea   house "}, {row: 0, col: 1, input: "  001 ", interpretation: "text"},
    {row: 1, col: 0, input: '="  formula  "'}, {row: 1, col: 1, input: "  =A1 ", interpretation: "text"},
  ]});
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 1, col: 1}, end: {row: 2, col: 2}}]});
  const model = getWorkbookTrimWhitespaceReadModel(session.snapshot()); expect(model.selectedCellCount).toBe(7);
  session.clearHistory(); const before = session.snapshot();
  expect((await session.execute(model.command!)).status).toBe("committed");
  const after = session.snapshot(); expect(after.history.undoDepth).toBe(1);
  expect(after.workbook.cell(id, {row: 0, col: 0})?.value).toBe("tea house");
  expect(after.workbook.cell(id, {row: 0, col: 1})?.value).toBe("001");
  expect(after.workbook.cell(id, {row: 1, col: 0})?.value).toBe("  formula  ");
  expect(after.workbook.cell(id, {row: 1, col: 1})?.value).toBe("=A1");
  expect(await session.execute(model.command!)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect((await session.execute(getWorkbookTrimWhitespaceReadModel(session.snapshot()).command!)).status).toBe("unchanged"); session.dispose();
});
it("disables excessive selections and refuses commands during editing", async () => {
  const session = createWorkbookSession({rows: 1_000_000_000, cols: 3}, () => {});
  const command = getWorkbookTrimWhitespaceReadModel(session.snapshot()).command!;
  await session.selectHeader(id, {kind: "all"}); expect(getWorkbookTrimWhitespaceReadModel(session.snapshot())).toMatchObject({enabled: false, errorCode: "sourceTooLarge"});
  session.goTo("A1"); session.beginEdit(); const before = session.snapshot();
  expect(getWorkbookTrimWhitespaceReadModel(before).enabled).toBe(false);
  expect((await session.execute(command)).status).toBe("rejected"); expect(session.snapshot()).toBe(before); session.dispose();
});

it("disables cleanup for selections intersecting generated PivotTable output", async () => {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20"); session.goTo("A1");
  const insertion = createWorkbookPivotInsertion(session);
  expect((await insertion.submit({name: "Report", initialFieldPlacement: "automatic", destination: {kind: "existingSheet", sheetId: id, anchor: "F8"}})).status).toBe("committed");
  expect(getWorkbookTrimWhitespaceReadModel(session.snapshot())).toMatchObject({enabled: false, errorCode: "structuredRange"});
  session.goTo("A2"); expect(getWorkbookTrimWhitespaceReadModel(session.snapshot()).enabled).toBe(true);
  insertion.dispose(); session.dispose();
});
