import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPrintReadModel, getWorkbookPageLayoutReadModel} from "../workbook-print-read-model";
import {createWorkbookPrintSettingsCommand} from "../workbook-print-settings";
const sheetId = "sheet-1";
it("prints formulas, spills, formatted blanks and conditional formatting from retained versions", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "={1.5,2}"}]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "0.00"}}, {row: 2, col: 2, format: {bgColor: "#ff0000"}}]});
  await session.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=A1>1"}, format: {bold: true}}});
  const before = session.snapshot(), model = getWorkbookPrintReadModel(before), cells = model.sheets[0].cells;
  expect(cells).toEqual(expect.arrayContaining([
    expect.objectContaining({row: 0, col: 0, text: "1.50", format: expect.objectContaining({bold: true})}),
    expect.objectContaining({row: 0, col: 1, text: "2"}), expect.objectContaining({row: 2, col: 2, text: "", format: {bgColor: "#ff0000"}}),
  ]));
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}]});
  expect(getWorkbookPrintReadModel(before)).toEqual(model); expect(Object.isFrozen(cells)).toBe(true); session.dispose();
});
it("includes intersecting merge anchors and repeat title corners outside an explicit print area", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "Merged"}, {row: 0, col: 0, input: "Corner"}, {row: 0, col: 4, input: "Column"}, {row: 4, col: 0, input: "Row"}]});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "reject"});
  await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
    printArea: [{start: {row: 3, col: 3}, end: {row: 4, col: 4}}], repeatRows: {start: 0, end: 0}, repeatColumns: {start: 0, end: 0},
  }}));
  const model = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
  expect(model.regions).toEqual([{topLeft: {row: 3, col: 3}, bottomRight: {row: 4, col: 4}}]);
  expect(model.cells.map(cell => cell.text)).toEqual(["Corner", "Column", "Merged", "Row"]);
  expect(model.merges["2,2"]).toEqual({start: {row: 2, col: 2}, end: {row: 3, col: 3}}); session.dispose();
});
it("keeps print scope transient, honors sheet print areas and excludes hidden sheets", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("1\t2\n3\t4");
  const before = session.snapshot();
  expect(session.setPrintScope("selection")).toBe(true);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  expect(session.setPrintScope("selection")).toBe(false);
  session.select(sheetId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].cells.map(cell => cell.text)).toEqual(["4"]);
  await session.createSheet("Other"); const other = session.snapshot().activeSheetId;
  await session.execute({kind: "cells.write", sheetId: other, writes: [{row: 3, col: 3, input: "Other"}]});
  session.setPrintScope("workbook"); expect(getWorkbookPrintReadModel(session.snapshot()).sheets).toHaveLength(2);
  await session.execute({kind: "sheet.setVisibility", sheetId: other, visibility: "hidden"});
  expect(getWorkbookPrintReadModel(session.snapshot()).sheets.map(sheet => sheet.sheetId)).toEqual([sheetId]);
  session.dispose(); expect(session.setPrintScope("active-sheet")).toBe(false);
});
it("prints retained pivot results and chart samples without refreshing or changing the workbook", async () => {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "pivot.create", name: "Revenue", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Sales", zIndex: 1,
    anchor: {cell: {row: 10, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}}}});
  const before = session.snapshot(), model = getWorkbookPrintReadModel(before).sheets[0];
  expect(model.cells.filter(cell => cell.row >= 5).some(cell => cell.text === "30")).toBe(true);
  expect(model.cells.some(cell => cell.pivotTableStyle)).toBe(true);
  expect(model.sheetObjects[0].chartData?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
  expect(model.regions[0].bottomRight.row).toBeGreaterThanOrEqual(10); expect(session.snapshot()).toBe(before); session.dispose();
});
it("rejects oversized previews without returning a partial model", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}); await session.pasteText("1\t2\t3");
  expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxCells: 2})).toThrow();
  expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxCells: 0})).toThrow(RangeError);
  expect(getWorkbookPrintReadModel(session.snapshot(), {maxCells: 3}).sheets[0].cells).toHaveLength(3); session.dispose();
});
it("suppresses hidden, filtered and collapsed cells while retaining visible parts of merged cells", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Merged\n\nHeader\n1\n2\nCollapsed");
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]});
  await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "print"}, range: {start: {row: 2, col: 0}, end: {row: 4, col: 0}},
    hasHeaders: true, hasTotals: false, criteria: {0: {type: "greaterThan", value: 1}}});
  await session.execute({kind: "outline.create", sheetId, axis: "row", start: 5, end: 5, collapsed: true});
  const model = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
  expect(model.cells.map(cell => cell.text)).toEqual(["Merged", "Header", "2"]);
  expect(model.hiddenRows[0]).toBe(true); expect(model.hiddenRows[5]).toBe(true); expect(model.filteredRows[3]).toBe(true); session.dispose();
});
it("retains table style and image metadata in print content", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}); await session.pasteText("Amount\n10");
  expect((await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 1, col: 0}, hasHeaders: true})).status).toBe("committed");
  await session.execute({kind: "image.create", definition: {sheetId, name: "Logo", zIndex: 2,
    anchor: {cell: {row: 4, col: 2}, offsetX: 2, offsetY: 3, width: 120, height: 50}, image: {contentType: "image/png", data: "AQ==", description: "Company logo"}}});
  const model = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
  expect(model.tables).toHaveLength(1); expect(model.tables[0].name).toBe("Sales");
  expect(model.sheetObjects[0].object).toMatchObject({kind: "image", image: {description: "Company logo", data: "AQ=="}});
  expect(model.regions[0].bottomRight).toEqual({row: 4, col: 2}); session.dispose();
});

it("reads page geometry without materializing print cells and ignores print selection scope", async () => {
  const session = createWorkbookSession({rows: 100, cols: 20}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 70, col: 15, input: "End"}]});
  await session.execute({kind: "outline.create", sheetId, axis: "row", start: 3, end: 5, collapsed: true});
  session.setPrintScope("selection");
  const captured = session.snapshot();
  const guarded = {...captured, workbook: {...captured.workbook,
    document: () => {throw new Error("Page geometry must not read the document cells");},
    nonBlankCells: () => {throw new Error("Page geometry must not enumerate cells");},
    chartData: () => {throw new Error("Page geometry must not materialize chart data");},
  }};
  const page = getWorkbookPageLayoutReadModel(guarded);
  expect(page.regions).toEqual([{topLeft: {row: 70, col: 15}, bottomRight: {row: 70, col: 15}}]);
  expect(page.hiddenRows[3]).toBe(true); expect(Object.isFrozen(page.regions)).toBe(true);
  expect(getWorkbookPrintReadModel(captured).sheets[0].regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}]);
  await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
    printArea: [{start: {row: 0, col: 0}, end: {row: 60, col: 10}}], manualRowBreaks: [20], repeatRows: {start: 0, end: 1},
  }}));
  const changed = getWorkbookPageLayoutReadModel(session.snapshot());
  expect(changed.regions[0].bottomRight).toEqual({row: 60, col: 10});
  expect(changed.settings.manualRowBreaks).toEqual([20]);
  expect(getWorkbookPageLayoutReadModel(captured)).toEqual(page);
  session.dispose();
});

it("passes the resolved worksheet default through both print geometry read models", () => {
  const seed = createWorkbookSession({}, () => {}), document = seed.snapshot().workbook.document();
  expect(getWorkbookPageLayoutReadModel(seed.snapshot()).defaultRowHeight).toBe(24);
  expect(getWorkbookPrintReadModel(seed.snapshot()).sheets.map(sheet => sheet.defaultRowHeight)).toEqual([24]);
  seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    [sheetId]: {...document.sheets[sheetId], defaultRowHeight: 17}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(getWorkbookPrintReadModel(loaded.session.snapshot()).sheets.map(sheet => sheet.defaultRowHeight)).toEqual([17]);
    expect(getWorkbookPageLayoutReadModel(loaded.session.snapshot()).defaultRowHeight).toBe(17);
  } finally {loaded.session.dispose();}
});
