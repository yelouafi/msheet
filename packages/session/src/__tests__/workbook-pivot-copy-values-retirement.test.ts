import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
it("copies the original displayed Pivot results into durable frozen values", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}), sourceId = "sheet-1";
  try {
    await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    await s.createSheet("Report"); const id = s.snapshot().activeSheetId;
    expect(await s.execute({kind: "pivot.create", sheetId: id, name: "Report", anchor: {row: 0, col: 0}, source: {kind: "range", sheetId: sourceId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "manual"}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [
      {id: "units-sum", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum"},
      {id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum", displayFormat: "0.00"},
    ]}})).toMatchObject({status: "committed"});
    await s.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 4, input: "Note"}]});
    s.select(id, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 1, col: 4}}]});
    expect(s.copySelection()).toMatchObject({status: "copied", text: "20.00\t\tNote"});
    const mixed = s.exportClipboardDocuments()![0].sheet.cells;
    expect(mixed.find(c => c.row === 1 && c.col === 2)?.data).toMatchObject({content: {kind: "literal", input: "20", value: {kind: "number", value: 20}}});
    expect(mixed.find(c => c.row === 1 && c.col === 3)).toBeUndefined();
    expect(mixed.find(c => c.row === 1 && c.col === 4)?.data).toMatchObject({content: {kind: "literal", input: "Note"}});
    s.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 2}}]});
    expect(s.copySelection()).toMatchObject({status: "copied", text: ["Region\tSum of Units\tSum of Sales", "East\t2\t20.00", "West\t3\t30.00", "Grand Total\t5\t50.00"].join("\n")});
    const cells = s.exportClipboardDocuments()![0].sheet.cells;
    expect(cells.find(c => c.row === 0 && c.col === 0)?.data).toMatchObject({content: {kind: "literal", input: "Region", value: "Region"}});
    expect(cells.find(c => c.row === 1 && c.col === 2)?.data).toMatchObject({content: {kind: "literal", input: "20", value: {kind: "number", value: 20}}, format: {displayFormat: "0.00"}});
    await s.clearHistory(); s.selectCell(id, {row: 6, col: 5}); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"}); const after = s.snapshot();
    expect(after.workbook.cell(id, {row: 6, col: 5})).toMatchObject({input: "Region", value: "Region"});
    expect(after.workbook.cell(id, {row: 7, col: 7})).toMatchObject({input: "20", value: {kind: "number", value: 20}, format: {displayFormat: "0.00"}});
    expect(after.workbook.cell(id, {row: 9, col: 7})?.value).toEqual({kind: "number", value: 50});
    expect(after.workbook.document().sheets[id].cells.find(c => c.row === 7 && c.col === 7)?.data.content).toMatchObject({kind: "literal"});
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    await s.execute({kind: "cells.write", sheetId: sourceId, writes: [{row: 1, col: 2, input: "25"}]});
    expect(await s.execute({kind: "pivot.refresh", pivotIds: [s.snapshot().workbook.pivotReports()[0].id]})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(id, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 25});
    expect(s.snapshot().workbook.cell(id, {row: 7, col: 7})?.value).toEqual({kind: "number", value: 20});
  } finally {s.dispose();}
});

it.each(["whole", "partial", "mixed"] as const)("Cut captures %s generated Pivot output as frozen copy values", async selectionKind => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}), sourceId = "sheet-1";
  try {
    await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    await s.createSheet("Report"); const id = s.snapshot().activeSheetId;
    expect(await s.execute({kind: "pivot.create", sheetId: id, name: "Report", anchor: {row: 0, col: 0}, source: {kind: "range", sheetId: sourceId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "manual"}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [
      {id: "units-sum", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum"},
      {id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum", displayFormat: "0.00"},
    ]}})).toMatchObject({status: "committed"});
    await s.execute({kind: "cells.write", sheetId: sourceId, writes: [{row: 1, col: 2, input: "25"}]});
    await s.execute({kind: "pivot.refresh", pivotIds: [s.snapshot().workbook.pivotReports()[0].id]});
    await s.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 4, input: "Note"}]});
    const range = selectionKind === "whole" ? {start: {row: 0, col: 0}, end: {row: 3, col: 2}} : {start: {row: 1, col: 2}, end: {row: 1, col: selectionKind === "mixed" ? 4 : 2}};
    await s.clearHistory(); s.select(id, {activeCell: range.start, ranges: [range]}); const beforeCut = s.snapshot().workbook.document();
    expect(s.cutSelection()).toMatchObject({status: "cut", clipboard: {mode: "copy"}});
    expect(s.snapshot().clipboardOverlayVisible).toBe(true); expect(s.snapshot().workbook.document()).toEqual(beforeCut);
    s.selectCell(id, {row: 6, col: 5}); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"}); const after = s.snapshot();
    expect(after.workbook.cell(id, {row: 0, col: 0})?.value).toBe("Region");
    expect(after.workbook.cell(id, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 25});
    expect(after.workbook.cell(id, selectionKind === "whole" ? {row: 7, col: 7} : {row: 6, col: 5})).toMatchObject({input: "25", value: {kind: "number", value: 25}, format: {displayFormat: "0.00"}});
    if (selectionKind === "mixed") {expect(after.workbook.cell(id, {row: 6, col: 7})?.input).toBe("Note"); expect(after.workbook.cell(id, {row: 1, col: 4})?.input).toBe("Note");}
    expect(after.clipboard).toBe(before.clipboard); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
