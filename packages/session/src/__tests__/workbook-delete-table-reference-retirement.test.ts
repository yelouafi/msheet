import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookCellShiftReadModel} from "../runtime";

it.each(["up", "left"] as const)("restores every original table-reference owner after deletion %s", async shift => {
  const session = createWorkbookSession({rows: 6, cols: 6}, error => {throw error;});
  const sheetId = "sheet-1", range = {start: {row: 1, col: 1}, end: {row: 2, col: 1}};
  const axis = shift === "up" ? "row" : "column";
  try {
    await session.createSheet("Sheet2");
    const auditSheetId = session.snapshot().activeSheetId;
    expect(await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "H"}, {row: 2, col: 1, input: "1"}]},
      {kind: "table.create", sheetId, ...range, name: "T", hasHeaders: true},
      {kind: "cells.write", sheetId: auditSheetId, writes: [{row: 0, col: 0, input: "=T[H]"}]},
      {kind: "name.setFormula", name: "TableFormulaOwner", sheetId: auditSheetId, baseCell: {row: 0, col: 0}, refersTo: "=T[H]"},
      {kind: "conditionalFormat.create", sheetId: auditSheetId, definition: {
        ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
        condition: {type: "formula", formula: "=T[H]>0"}, format: {bold: true},
      }},
      {kind: "dataValidation.create", sheetId: auditSheetId, definition: {
        ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "customFormula", formula: "=T[H]>0", formulaAnchor: {row: 2, col: 0}},
      }},
    ]})).toMatchObject({status: "committed"});
    const tableId = Object.values(session.snapshot().workbook.tables)[0].id;
    const cfId = session.snapshot().workbook.sheet(auditSheetId).conditionalFormats![0].id;
    const dvId = session.snapshot().workbook.sheet(auditSheetId).dataValidationRules![0].id;
    await session.clearHistory();
    session.select(sheetId, {activeCell: range.start, ranges: [range]});
    const before = session.snapshot();
    const assertAvailable = async () => {
      await session.requestCellShiftAvailability();
      expect(getWorkbookCellShiftReadModel(session.snapshot()).options.find(option => option.axis === axis && option.operation === "delete")?.enabled).toBe(true);
    };
    const assertInvalidated = () => {
      const workbook = session.snapshot().workbook;
      expect(workbook.tables[tableId]).toBeUndefined();
      expect(workbook.cell(auditSheetId, {row: 0, col: 0})?.input).toBe("=#REF!");
      expect(Object.values(workbook.namedRanges).find(name => name.name === "TableFormulaOwner")).toMatchObject({refersTo: "=#REF!"});
      expect(workbook.sheet(auditSheetId).conditionalFormats?.find(rule => rule.id === cfId)?.condition).toEqual({type: "formula", formula: "=#REF!>0"});
      expect(workbook.sheet(auditSheetId).dataValidationRules?.find(rule => rule.id === dvId)?.condition).toMatchObject({kind: "customFormula", formula: "=#REF!>0"});
    };
    await assertAvailable();
    expect(await session.execute({kind: "session.shiftSelectionCells", axis, operation: "delete"})).toMatchObject({status: "committed"});
    assertInvalidated();
    const after = session.snapshot();
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await assertAvailable();
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    assertInvalidated(); await assertAvailable();
  } finally {session.dispose();}
});
