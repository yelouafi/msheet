import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotItemFilterReadModel} from "../runtime";
it("keeps original formula-backed dates out of automatic Values and formats filter members semantically", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Date\tProduct\tRegion\tUnits\tSales\tRaw Date\n=F2\tA\tEast\t2\t20\t2026-01-01\n=F3\tB\tWest\t3\t30\t2026-01-02")).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "cells.format", sheetId: "sheet-1", writes: [1, 2].map(row => ({row, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "workbook.setSettings", settings: {dateOrderPreference: "ymd"}})).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 4}}]});
    expect(s.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})).toMatchObject({input: "=F2", source: {kind: "formula"}});
    await s.clearHistory();
    const before = s.snapshot(), insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    expect(model.fields.map(({name, kind}) => ({name, kind}))).toEqual([
      {name: "Date", kind: "date"}, {name: "Product", kind: "text"}, {name: "Region", kind: "text"}, {name: "Units", kind: "number"}, {name: "Sales", kind: "number"}]);
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), created = s.snapshot(), date = initial.fields.find(field => field.name === "Date")!;
    expect(initial.measures.map(measure => measure.caption)).toEqual(["Sum of Units", "Sum of Sales"]);
    const member = created.workbook.cell(initial.sheetId, {row: 1, col: 0});
    expect(member).toMatchObject({value: {kind: "number", value: 46023}, format: {displayFormat: "yyyy-mm-dd"}});
    expect(member?.source).toBeUndefined();
    expect(await s.execute(initial.areas.find(area => area.area === "rows")!.items.find(item => item.fieldId === date.id)!.moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const filtered = s.snapshot(), filterId = read().areas.find(area => area.area === "filters")!.items[0].id;
    const members = () => getWorkbookPivotItemFilterReadModel(s.snapshot(), initial.pivotId, filterId)!.members;
    expect(members().map(member => member.label)).toEqual(["2026-01-01", "2026-01-02"]);
    expect(members().map(member => member.count)).toEqual([1, 1]);
    expect(filtered.history.undoDepth).toBe(2);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(created.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    expect(members().map(member => member.label)).toEqual(["2026-01-01", "2026-01-02"]);
  } finally {s.dispose();}
});
