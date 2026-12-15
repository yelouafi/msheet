import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {captureWorkbookConditionalFormatTarget, createWorkbookConditionalFormatEditor} from "../workbook-conditional-format-editor";

// The panel can be created after the command that opened it ran (its code loads lazily, or its opening waited for
// another panel's draft): the capture taken then owns the rules.
const cell = (row: number, col: number) => ({activeCell: {row, col}, ranges: [{start: {row, col}, end: {row, col}}]});
const bold = {kind: "addConditionalFormatRule" as const, condition: {type: "cellValue" as const, operator: "greaterThan" as const, value: 1}, format: {bold: true}};

async function twoSheets() {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  await session.createSheet("Other");
  session.activateSheet("sheet-1");
  session.select("sheet-1", cell(1, 1));
  return session;
}

it("owns the captured sheet and starts from its captured selection when another sheet is active", async () => {
  const session = await twoSheets(), capture = captureWorkbookConditionalFormatTarget(session.snapshot());
  expect(capture).toEqual({sheetId: "sheet-1", selection: cell(1, 1)});
  session.activateSheet("sheet-2");
  session.select("sheet-2", cell(4, 3));
  const editor = createWorkbookConditionalFormatEditor(session, capture);
  expect([editor.sheetId, editor.readPanel()?.sheetName, editor.read()?.selectionRangeText]).toEqual(["sheet-1", "Sheet1", "B2"]);
  // The ranges the panel shows for its selection scope are the ones its commands use.
  expect(editor.getCurrentSelectionRanges()).toEqual([{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]);
  expect(await editor.dispatchRuleCommand(bold)).toBe(true);
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats?.map(rule => rule.ranges)).toEqual([[{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]]);
  expect(session.snapshot().workbook.sheet("sheet-2").conditionalFormats ?? []).toEqual([]);
  editor.dispose(); session.dispose();
});

it("starts from the live selection when it is still on the captured sheet, and from the capture when it is not", async () => {
  const session = await twoSheets(), capture = captureWorkbookConditionalFormatTarget(session.snapshot());
  session.select("sheet-1", cell(2, 2));
  const sameSheet = createWorkbookConditionalFormatEditor(session, capture);
  expect(sameSheet.read()?.selectionRangeText).toBe("C3");
  session.activateSheet("sheet-2");
  session.select("sheet-2", cell(2, 2));
  const otherSheet = createWorkbookConditionalFormatEditor(session, capture);
  expect(otherSheet.read()?.selectionRangeText).toBe("B2");
  sameSheet.dispose(); otherSheet.dispose(); session.dispose();
});

it("keeps today's behaviour without a capture: the active sheet and selection at creation", async () => {
  const session = await twoSheets();
  session.activateSheet("sheet-2");
  session.select("sheet-2", cell(3, 0));
  const editor = createWorkbookConditionalFormatEditor(session);
  expect([editor.sheetId, editor.readPanel()?.sheetName, editor.read()?.selectionRangeText]).toEqual(["sheet-2", "Other", "A4"]);
  editor.dispose(); session.dispose();
});

it.each(["deleted", "hidden"] as const)("reads nothing once the captured sheet is %s, before or after creation", async how => {
  for (const when of ["before", "after"] as const) {
    const session = await twoSheets(), capture = captureWorkbookConditionalFormatTarget(session.snapshot());
    session.activateSheet("sheet-2");
    const remove = () => session.execute(how === "deleted" ? {kind: "sheet.delete", sheetId: "sheet-1"} : {kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"});
    if (when === "before") expect((await remove()).status).toBe("committed");
    const editor = createWorkbookConditionalFormatEditor(session, capture);
    if (when === "after") {
      expect(editor.readPanel()?.sheetName).toBe("Sheet1");
      expect((await remove()).status).toBe("committed");
    }
    expect([how, when, editor.read(), editor.readPanel()]).toEqual([how, when, null, null]);
    editor.dispose(); session.dispose();
  }
});

it("keeps the captured sheet through a rename and reads its name live", async () => {
  const session = await twoSheets(), capture = captureWorkbookConditionalFormatTarget(session.snapshot());
  session.activateSheet("sheet-2");
  const editor = createWorkbookConditionalFormatEditor(session, capture);
  expect((await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Budget"})).status).toBe("committed");
  expect([editor.sheetId, editor.readPanel()?.sheetName]).toEqual(["sheet-1", "Budget"]);
  editor.dispose(); session.dispose();
});

// Worksheets keep their size through a structural delete, so the captured selection stays in bounds and in place
// (Excel leaves the selection where it was); reconciliation still bounds it to the sheet.
it("keeps a captured selection in place, within the sheet, through a structural delete", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  await session.createSheet("Other");
  session.activateSheet("sheet-1");
  session.select("sheet-1", cell(1, 4));
  const capture = captureWorkbookConditionalFormatTarget(session.snapshot());
  session.activateSheet("sheet-2");
  expect((await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "delete", index: 0, count: 3})).status).toBe("committed");
  const columns = session.snapshot().workbook.sheet("sheet-1").columns;
  const editor = createWorkbookConditionalFormatEditor(session, capture);
  const active = editor.snapshot().selection.activeCell;
  expect([columns, active.row, active.col, editor.read()?.selectionRangeText]).toEqual([5, 1, 4, "E2"]);
  editor.dispose(); session.dispose();
});

it("captures the selection a reference pick began from while the pick moves the selection", async () => {
  const session = await twoSheets();
  expect(session.beginReferencePick({targetId: "applyRange", mode: "range", allowMultiple: true, sheetPolicy: "owner", ownerSheetId: "sheet-1"})).toBe(true);
  session.goTo("D5");
  expect(captureWorkbookConditionalFormatTarget(session.snapshot())).toEqual({sheetId: "sheet-1", selection: cell(1, 1)});
  session.cancelReferencePick();
  session.dispose();
});
