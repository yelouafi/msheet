import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPrintReadModel, getWorkbookPageLayoutReadModel} from "../workbook-print-read-model";
import {createWorkbookPrintSettingsCommand} from "../workbook-print-settings";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
const sheetId = "sheet-1";
it.each(["bold-only", "two-hidden"] as const)("charges only kept fills at maxCells two: %s", async kind => {
  const seed = createWorkbookSession({rows: 3, cols: 1}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [{start: 0, end: 0, format: kind === "bold-only" ? {bold: true} : {bgColor: "#ffff00"}}];
  const loaded = loadWorkbookSession(doc, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings",
      settings: {printArea: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]}}))).status).toBe("committed");
    if (kind === "two-hidden") expect((await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row",
      writes: [{index: 0, hidden: true}, {index: 2, hidden: true}]})).status).toBe("committed");
    const before = session.snapshot(), model = getWorkbookPrintReadModel(before, {maxCells: 2});
    expect(model.sheets).toHaveLength(1);
    expect(model.sheets[0].cells).toEqual([]); expect(model.sheets[0].contextCells).toEqual([]);
    expect(model.sheets[0].fillRuns).toEqual(kind === "bold-only" ? [] : [
      {row: 1, startCol: 0, endCol: 0, backgroundColor: "#ffff00"},
    ]);
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it("presents custom palette fills and keeps retained print snapshots after palette publication", async () => {
  const seed = createWorkbookSession({rows: 3, cols: 1}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.colorTheme = {colors: {...OFFICE_COLOR_THEME.colors, lt1: "#123456"}};
  doc.sheets[sheetId].columnFormats = [{start: 0, end: 0, format: {bgColor: {kind: "theme", slot: "lt1"}}}];
  const loaded = loadWorkbookSession(doc, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session, before = session.snapshot();
  try {
    const retained = getWorkbookPrintReadModel(before);
    expect(retained.sheets).toHaveLength(1); expect(retained.sheets[0].cells).toEqual([]);
    expect(retained.sheets[0].fillRuns).toEqual([{row: 0, startCol: 0, endCol: 0, backgroundColor: "#123456"}]);
    expect((await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: before.workbook.colorTheme,
      colorTheme: {colors: {...before.workbook.colorTheme.colors, lt1: "#654321"}}})).status).toBe("committed");
    expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].fillRuns).toEqual([
      {row: 0, startCol: 0, endCol: 0, backgroundColor: "#654321"},
    ]);
    expect(getWorkbookPrintReadModel(before)).toEqual(retained);
    expect(retained.sheets[0].fillRuns[0].backgroundColor).toBe("#123456");
  } finally {session.dispose();}
});
it("selects two left and one right content context per visible printed row and repeat block", async () => {
  const session = createWorkbookSession({rows: 10, cols: 20}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "too far"}, {row: 0, col: 1, input: "second"}, {row: 0, col: 2, input: "nearest"},
    {row: 0, col: 3, input: "printed"}, {row: 0, col: 6, input: "right"}, {row: 0, col: 7, input: "beyond right"},
    {row: 1, col: 2, input: "hidden row"}, {row: 2, col: 1, input: "repeat context"},
  ]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {bold: true, bgColor: "#ff0000"}}]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"}, scaling: {kind: "actual"}, printGridlines: true, printHeadings: false, printArea: [{start: {row: 0, col: 3}, end: {row: 1, col: 5}}], repeatRows: {start: 2, end: 2}}});
  const before = session.snapshot(), sheet = getWorkbookPrintReadModel(before).sheets[0];
  expect(sheet.cells.map(cell => [cell.row, cell.col, cell.text])).toEqual([[0, 3, "printed"]]);
  expect(sheet.contextCells.map(cell => [cell.row, cell.col, cell.text])).toEqual([[0, 1, "second"], [0, 2, "nearest"], [0, 6, "right"], [2, 1, "repeat context"]]);
  expect(sheet.contextCells[1]).toMatchObject({hasContent: true, textAlign: "left", format: {bold: true, bgColor: "#ff0000"}});
  expect(session.snapshot()).toBe(before);
  session.dispose();
});

it("bounds context at 256 physical columns including hidden margins", async () => {
  const session = createWorkbookSession({rows: 5, cols: 520}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "257 away"}, {row: 1, col: 1, input: "256 away"},
    {row: 2, col: 2, input: "255 away"}, {row: 3, col: 1, input: "hidden"}, {row: 3, col: 2, input: "visible"},
    {row: 4, col: 514, input: "257 right"}, {row: 2, col: 513, input: "256 right"},
  ]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
  await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"}, scaling: {kind: "actual"}, printGridlines: true, printHeadings: false, printArea: [{start: {row: 0, col: 257}, end: {row: 4, col: 257}}]}});
  const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
  expect(sheet.cells).toEqual([]);
  expect(sheet.contextCells.map(cell => [cell.row, cell.col, cell.text])).toEqual([[2, 2, "255 away"], [2, 513, "256 right"], [3, 2, "visible"]]);
  session.dispose();
});

it("charges context to its own budget and rejects the whole preview at its limit", async () => {
  const session = createWorkbookSession({rows: 5, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "second"}, {row: 0, col: 1, input: "nearest"}, {row: 0, col: 2, input: "printed"}, {row: 0, col: 3, input: "right"},
  ]});
  await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"}, scaling: {kind: "actual"}, printGridlines: true, printHeadings: false, printArea: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}]}});
  expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxCells: 1})).toThrow("Print preview exceeds 1 context cells. Choose a smaller print area.");
  expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxCells: 1, maxContextCells: 2})).toThrow("Print preview exceeds 2 context cells. Choose a smaller print area.");
  const model = getWorkbookPrintReadModel(session.snapshot(), {maxCells: 1, maxContextCells: 3});
  expect(model.sheets).toHaveLength(1);
  expect(model.sheets[0].cells).toHaveLength(1);
  expect(model.sheets[0].contextCells).toHaveLength(3);
  expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxContextCells: 0})).toThrow("Print context cell limit must be a positive integer.");
  session.dispose();
});

it("crosses disjoint repeat columns and title rows while excluding filtered context rows", async () => {
  const session = createWorkbookSession({rows: 10, cols: 15}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 2, input: "corner context"}, {row: 1, col: 11, input: "Filter"},
    {row: 2, col: 2, input: "title right"}, {row: 2, col: 4, input: "second"}, {row: 2, col: 5, input: "nearest"},
    {row: 2, col: 7, input: "printed"}, {row: 2, col: 10, input: "right"}, {row: 2, col: 11, input: "1"},
    {row: 3, col: 2, input: "filtered context"}, {row: 3, col: 7, input: "filtered printed"}, {row: 3, col: 11, input: "0"},
    {row: 4, col: 11, input: "1"},
  ]});
  expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "context"},
    range: {start: {row: 1, col: 11}, end: {row: 4, col: 11}}, hasHeaders: true, hasTotals: false,
    criteria: {11: {type: "greaterThan", value: 0}}})).status).toBe("committed");
  expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
    printArea: [{start: {row: 2, col: 7}, end: {row: 4, col: 8}}], repeatRows: {start: 0, end: 0}, repeatColumns: {start: 0, end: 0},
  }}))).status).toBe("committed");
  const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
  expect(sheet.filteredRows[3]).toBe(true);
  expect(sheet.cells.map(cell => [cell.row, cell.col, cell.text])).toEqual([[2, 7, "printed"]]);
  expect(sheet.contextCells.map(cell => [cell.row, cell.col, cell.text])).toEqual([
    [0, 2, "corner context"], [2, 2, "title right"], [2, 4, "second"], [2, 5, "nearest"], [2, 10, "right"], [4, 11, "1"],
  ]);
  session.dispose();
});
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

it.each([
  {side: "left", owner: 0, headers: 1, start: 3, end: 5, align: "left" as const},
  {side: "right", owner: 5, headers: 3, start: 0, end: 2, align: "right" as const},
])("does not charge hidden headers to $side context walk slots", async ({owner, headers, start, end, align}) => {
  const session = createWorkbookSession({rows: 4, cols: 8}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: owner, input: "abcdefghijklmnopqrstuvwx"},
      {row: 0, col: headers, input: "Header1"}, {row: 0, col: headers + 1, input: "Header2"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: owner, format: {align, fontSize: 16}}]})).status).toBe("committed");
    expect((await session.execute({kind: "table.create", sheetId, name: "Hidden", start: {row: 0, col: headers}, end: {row: 1, col: headers + 1}, hasHeaders: true})).status).toBe("committed");
    expect((await session.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
      orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
      scaling: {kind: "actual"}, printGridlines: true, printHeadings: false,
      printArea: [{start: {row: 0, col: start}, end: {row: 0, col: end}}],
    }})).status).toBe("committed");
    const model = getWorkbookPrintReadModel(session.snapshot(), {maxContextCells: 1});
    expect(model.sheets).toHaveLength(1);
    expect(model.sheets[0].cells).toEqual([]);
    expect(model.sheets[0].contextCells.map(cell => [cell.col, cell.text, cell.textAlign])).toEqual([[owner, "abcdefghijklmnopqrstuvwx", align]]);
  } finally {session.dispose();}
});

it("retains a generated spill context child and removes it after the spill shrinks", async () => {
  const session = createWorkbookSession({rows: 4, cols: 8}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: '={1,"abcdefghijklmnopqrstuvwx"}'}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
      orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
      scaling: {kind: "actual"}, printGridlines: true, printHeadings: false,
      printArea: [{start: {row: 0, col: 3}, end: {row: 0, col: 5}}],
    }})).status).toBe("committed");
    const captured = session.snapshot(), before = getWorkbookPrintReadModel(captured);
    expect(before.sheets[0].cells).toEqual([]);
    expect(before.sheets[0].contextCells.map(cell => [cell.col, cell.text])).toEqual([[1, "1"], [2, "abcdefghijklmnopqrstuvwx"]]);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1}"}]})).status).toBe("committed");
    expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].contextCells.map(cell => [cell.col, cell.text])).toEqual([[1, "1"]]);
    expect(getWorkbookPrintReadModel(captured)).toEqual(before);
  } finally {session.dispose();}
});

it("counts 2000 axis fill runs once each in the shared cell budget", () => {
  const seed = createWorkbookSession({rows: 2000, cols: 26}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [{start: 0, end: 25, format: {bgColor: "#ffff00"}}];
  doc.sheets[sheetId].cells = [
    {row: 0, col: 0, data: {content: {kind: "literal", input: "x", value: "x"}}},
    {row: 1999, col: 25, data: {content: {kind: "literal", input: "z", value: "z"}}},
  ];
  const loaded = loadWorkbookSession(doc, {resultAgreement: "recompute"}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session, before = session.snapshot();
  try {
    const sheet = getWorkbookPrintReadModel(before).sheets[0];
    expect(sheet.cells).toHaveLength(2); expect(sheet.contextCells).toEqual([]);
    expect(sheet.fillRuns).toHaveLength(2000);
    expect(sheet.fillRuns[0]).toEqual({row: 0, startCol: 0, endCol: 25, backgroundColor: "#ffff00"});
    expect(sheet.fillRuns[1999]).toEqual({row: 1999, startCol: 0, endCol: 25, backgroundColor: "#ffff00"});
    expect(getWorkbookPrintReadModel(before, {maxCells: 2002}).sheets[0].fillRuns).toHaveLength(2000);
    expect(() => getWorkbookPrintReadModel(before, {maxCells: 2001})).toThrow("Print preview exceeds 2001 cells. Choose a smaller print area.");
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it("omits hidden and filtered row fills and bold-only column runs", async () => {
  const seed = createWorkbookSession({rows: 10, cols: 3}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [{start: 1, end: 1, format: {bgColor: "#ffff00"}}, {start: 2, end: 2, format: {bold: true}}];
  const loaded = loadWorkbookSession(doc, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input: "1"}, {row: 2, col: 0, input: "0"}, {row: 3, col: 0, input: "1"},
    ]});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "fills"},
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, hasHeaders: true, hasTotals: false,
      criteria: {0: {type: "greaterThan", value: 0}}})).status).toBe("committed");
    await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 0}, end: {row: 3, col: 2}}],
    }}));
    const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(sheet.hiddenRows[1]).toBeUndefined(); expect(sheet.filteredRows[2]).toBe(true);
    expect(sheet.fillRuns).toEqual([
      {row: 0, startCol: 1, endCol: 1, backgroundColor: "#ffff00"},
      {row: 1, startCol: 1, endCol: 1, backgroundColor: "#ffff00"},
      {row: 3, startCol: 1, endCol: 1, backgroundColor: "#ffff00"},
    ]);
  } finally {session.dispose();}
});
it("includes filled repeated title rows and their disjoint corner outside the region", async () => {
  const seed = createWorkbookSession({rows: 10, cols: 6}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.sheets[sheetId].rowFormats = [{start: 0, end: 0, format: {bgColor: "#0000ff"}}];
  const loaded = loadWorkbookSession(doc, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 3, col: 3}, end: {row: 4, col: 5}}], repeatRows: {start: 0, end: 0}, repeatColumns: {start: 0, end: 0},
    }}));
    const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(sheet.fillRuns).toEqual([
      {row: 0, startCol: 0, endCol: 0, backgroundColor: "#0000ff"},
      {row: 0, startCol: 3, endCol: 5, backgroundColor: "#0000ff"},
    ]);
    expect(sheet.cells).toEqual([]); expect(sheet.contextCells).toEqual([]);
    expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxCells: 1})).toThrow("Print preview exceeds 1 cells. Choose a smaller print area.");
  } finally {session.dispose();}
});


it("publishes resolved print runs only for visible non-fill rich text", async () => {
  const seed = createWorkbookSession({rows: 5, cols: 2}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [0, 1, 2, 3].map(row => ({row, col: 0, input: "Hello"}))})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  for (const cell of document.sheets[sheetId].cells) if (cell.row !== 3)
    cell.data.content.runs = [{text: "He", font: {bold: true}}, {text: "llo"}];
  const loaded = loadWorkbookSession(document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: ";;;"}},
      {row: 2, col: 0, format: {displayFormat: '0;0;0;*x@'}},
    ]})).status).toBe("committed");
    const before = session.snapshot(), model = getWorkbookPrintReadModel(before);
    expect(model.sheets).toHaveLength(1);
    expect(model.sheets[0].cells).toHaveLength(4);
    expect(model.sheets[0].cells.map(cell => ({text: cell.text, runs: cell.runs}))).toEqual([
      {text: "Hello", runs: [{text: "He", font: {bold: true}}, {text: "llo"}]},
      {text: "", runs: undefined}, {text: "Hello", runs: undefined}, {text: "Hello", runs: undefined},
    ]);
    expect(model.sheets[0].cells[2].fill).toEqual({char: "x", index: 0});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});


it("publishes display-format colour for fontless print runs while retaining explicit blue", async () => {
  const seed = createWorkbookSession({rows: 2, cols: 5}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "RedBlue"}]})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells[0].data.format = {displayFormat: "0;0;0;[Red]@", textColor: "#000000"};
  document.sheets[sheetId].cells[0].data.content.runs = [{text: "Red"}, {text: "Blue", font: {textColor: "#0000ff"}}];
  const loaded = loadWorkbookSession(document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    const before = session.snapshot(), model = getWorkbookPrintReadModel(before);
    expect(model.sheets).toHaveLength(1); expect(model.sheets[0].cells).toHaveLength(1);
    expect(model.sheets[0].cells[0]).toMatchObject({text: "RedBlue", textColor: "#ff0000",
      runs: [{text: "Red"}, {text: "Blue", font: {textColor: "#0000ff"}}]});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});

it("retains both styled runs on a context owner to the left of print area D1", async () => {
  const seed = createWorkbookSession({rows: 2, cols: 5}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "OverflowBlue"}]})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells[0].data.content.runs = [
    {text: "Overflow", font: {bold: true}}, {text: "Blue", font: {italic: true, textColor: "#0000ff"}},
  ];
  const loaded = loadWorkbookSession(document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings",
      settings: {printArea: [{start: {row: 0, col: 3}, end: {row: 0, col: 3}}]}}))).status).toBe("committed");
    const before = session.snapshot(), model = getWorkbookPrintReadModel(before);
    expect(model.sheets).toHaveLength(1); expect(model.sheets[0].cells).toHaveLength(0);
    expect(model.sheets[0].contextCells).toHaveLength(1);
    expect(model.sheets[0].contextCells[0]).toMatchObject({row: 0, col: 2, text: "OverflowBlue", runs: [
      {text: "Overflow", font: {bold: true}}, {text: "Blue", font: {italic: true, textColor: "#0000ff"}},
    ]});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});

it("prints plain [Red] negatives and error values in the grid's display colours", async () => {
  const seed = createWorkbookSession({rows: 2, cols: 5}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "-5"}, {row: 0, col: 1, input: "=1/0"}]})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  const negative = document.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 0 && cell.col === 0);
  negative.data.format = {displayFormat: "0;[Red]-0", textColor: "#000000"};
  const loaded = loadWorkbookSession(document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    const model = getWorkbookPrintReadModel(session.snapshot());
    expect(model.sheets).toHaveLength(1);
    const cells = model.sheets[0].cells;
    expect(cells).toHaveLength(2);
    expect(cells[0]).toMatchObject({row: 0, col: 0, text: "-5", textColor: "#ff0000"});
    expect(cells[0]).not.toHaveProperty("runs");
    expect(cells[1]).toMatchObject({row: 0, col: 1, text: "#DIV/0!", textColor: "#cc0000"});
  } finally {session.dispose();}
});
