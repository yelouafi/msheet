import { expect, it } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { getBoundsLayoutRect } from "@msheet/grid-layout";
import { createWorkbookGridWindowInput } from "../workbook-grid-window";
import { buildWorkbookCanvasCells, createWorkbookCanvasCellSource } from "../workbook-canvas-cell-source";
import { DEFAULT_HYPERLINK_TEXT_COLOR } from "../hyperlink-style";
const sheetId = "sheet-1";

it("retains legacy text, formula and hyperlink presentation through real workbook cells", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Hello"}, {row: 1, col: 0, input: "=1+2"}, {row: 2, col: 0, input: "Docs"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {textColor: "#ff0000"}}]},
      {kind: "cells.annotate", sheetId, writes: [{row: 2, col: 0, hyperlink: {kind: "external", target: "https://example.com"}}]},
    ]})).status).toBe("committed");
    const captured = session.snapshot(), {layout} = createWorkbookGridWindowInput(captured);
    const window = {rowStart: 0, rowEnd: 2, colStart: 0, colEnd: 0};
    const cells = buildWorkbookCanvasCells(captured, layout, window);
    expect(cells[0]).toMatchObject({displayValue: "Hello", textAlign: "left", textColor: "#ff0000"});
    expect(cells[1]).toMatchObject({displayValue: "3", textAlign: "right"});
    expect(cells[2]).toMatchObject({displayValue: "Docs", textColor: DEFAULT_HYPERLINK_TEXT_COLOR, underline: true, strikethrough: false});
    expect(buildWorkbookCanvasCells(captured, layout, window, {showFormulas: true})[1].displayValue).toBe("=1+2");
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {textColor: "#112233", underline: false}}]});
    expect(buildWorkbookCanvasCells(session.snapshot(), layout, window)[2]).toMatchObject({textColor: "#112233", underline: false});
    expect(buildWorkbookCanvasCells(captured, layout, window)).toEqual(cells);
  } finally {session.dispose();}
});

it("paints replacement values, errors, formatting and merged bounds through canvas models", async () => {
  const session = createWorkbookSession({rows: 4, cols: 5}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Long heading"}, {row: 1, col: 0, input: "=1/0"}, {row: 2, col: 0, input: "=1.5*2"},
  ]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {bold: true, displayFormat: "0.00", bgColor: "#ffeeaa"}}]});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 2, colStart: 0, colEnd: 4});
  expect(cells).toHaveLength(14);
  expect(cells[0]).toMatchObject({displayValue: "Long heading", rect: {width: layout.columnBoundaries[2]}});
  expect(cells.find(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 0)).toMatchObject({displayValue: "#DIV/0!", textColor: "#cc0000"});
  expect(cells.find(cell => cell.bounds.topLeft.row === 2 && cell.bounds.topLeft.col === 0)).toMatchObject({displayValue: "3.00", textAlign: "right", backgroundColor: "#ffeeaa"});
  session.dispose();
});

it("clips overflowing text at content neighbors and retains captured editing/display options", async () => {
  const session = createWorkbookSession({rows: 4, cols: 5}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Heading"}, {row: 1, col: 0, input: "=1+2"}, {row: 0, col: 2, input: '=""'}]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bgColor: "#ff0000"}}]});
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const options = {showFormulas: true}, provider = createWorkbookCanvasCellSource(snapshot, layout, options);
  options.showFormulas = false;
  const models = provider.getReadModels({topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}});
  const source = provider.createSource(models[0], getBoundsLayoutRect(layout, models[0].bounds)!);
  expect(source?.textClipRect).toEqual({left: 0, width: layout.columnBoundaries[2]});
  expect(buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2})[1].backgroundColor).toBe("#ff0000");
  expect(provider.createSource(models[1], getBoundsLayoutRect(layout, models[1].bounds)!)?.displayText).toBe("=1+2");
  session.beginEdit();
  const current = buildWorkbookCanvasCells(session.snapshot(), layout, {rowStart: 0, rowEnd: 1, colStart: 0, colEnd: 1});
  expect(current[0].displayValue).toBe("");
  expect(provider.createSource(models[0], getBoundsLayoutRect(layout, models[0].bounds)!)?.displayText).toBe("Heading");
  expect(() => createWorkbookCanvasCellSource(snapshot, layout, {scale: 0})).toThrow(RangeError);
  session.dispose();
});

it("derives table painting from the captured workbook without host-built table models", async () => {
  const session = createWorkbookSession({rows: 4, cols: 5}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "9"}]});
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const window = {rowStart: 0, rowEnd: 1, colStart: 0, colEnd: 0};
  const before = buildWorkbookCanvasCells(snapshot, layout, window);
  expect(before[0].displayValue).toBe("Amount");
  expect(before[0].backgroundColor).not.toBeNull();
  await session.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
  expect(buildWorkbookCanvasCells(session.snapshot(), layout, window)[0]).toMatchObject({displayValue: "", backgroundColor: null});
  expect(buildWorkbookCanvasCells(snapshot, layout, window)).toEqual(before);
  session.dispose();
});

it("paints retained Pivot headers and values with their authored report style", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"},
  ]});
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum"}],
      style: {styleId: "mediumGreen", bandedRows: true, bandedColumns: false, showRowHeaders: true, showColumnHeaders: true}}})).status).toBe("committed");
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 2, colStart: 4, colEnd: 5});
  expect(cells.find(cell => cell.bounds.topLeft.row === 0 && cell.bounds.topLeft.col === 5)).toMatchObject({backgroundColor: "#548235", textColor: "#ffffff"});
  expect(cells.find(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 5)).toMatchObject({displayValue: "10"});
  await session.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 2, colStart: 4, colEnd: 5})).toEqual(cells);
  session.dispose();
});

it("paints checkbox states with executable replacement commands and hides them while editing", async () => {
  const session = createWorkbookSession({rows: 4, cols: 3}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "TRUE"}, {row: 1, col: 0, input: "FALSE"}, {row: 3, col: 0, input: "=1=1"},
  ]});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}],
    condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const window = {rowStart: 0, rowEnd: 3, colStart: 0, colEnd: 0};
  const cells = buildWorkbookCanvasCells(snapshot, layout, window);
  expect(cells.map(cell => cell.checkbox?.state)).toEqual(["checked", "unchecked", "blank", "invalid"]);
  expect(cells.map(cell => cell.displayValue)).toEqual(["", "", "", "TRUE"]);
  const command = cells[0].checkbox!.toggleCommand;
  if (command.kind !== "session.toggleCheckbox") throw new Error("Expected replacement command");
  expect((await session.execute(command)).status).toBe("committed");
  expect(buildWorkbookCanvasCells(session.snapshot(), layout, window)[0].checkbox?.state).toBe("unchecked");
  session.beginEdit();
  expect(buildWorkbookCanvasCells(session.snapshot(), layout, window)[0].checkbox).toBeUndefined();
  expect(buildWorkbookCanvasCells(snapshot, layout, window)).toEqual(cells);
  session.dispose();
});

it("stops neighboring text overflow at an otherwise blank checkbox", async () => {
  const session = createWorkbookSession({rows: 2, cols: 4}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Long heading"}]});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
  }});
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 3});
  expect(cells[2].checkbox?.state).toBe("blank");
  expect(cells[0].textClipRect).toEqual({left: 0, width: layout.columnBoundaries[2]});
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "TRUE"}]})).status).toBe("committed");
  expect(buildWorkbookCanvasCells(session.snapshot(), layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 3})[0].textClipRect).toEqual({left: 0, width: 200});
  await session.selectCell(sheetId, {row: 0, col: 2});
  session.beginEdit();
  const editing = buildWorkbookCanvasCells(session.snapshot(), layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 3});
  expect(editing).toHaveLength(4);
  expect(editing[2].checkbox).toBeUndefined();
  expect(editing[0].textClipRect).toEqual({left: 0, width: 400});
  session.dispose();
});

it("keeps high and low row cache entries distinct for text overflow and retained snapshots", async () => {
  const low = 1, high = 262145, session = createWorkbookSession({rows: high + 2, cols: 4}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: low, col: 0, input: "Low heading"}, {row: high, col: 0, input: "High heading"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: low, col: 2, input: '=""'}, {row: high, col: 1, input: '=""'}]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot), provider = createWorkbookCanvasCellSource(snapshot, layout);
    const highModels = provider.getReadModels({topLeft: {row: high, col: 0}, bottomRight: {row: high, col: 2}});
    const lowModels = provider.getReadModels({topLeft: {row: low, col: 0}, bottomRight: {row: low, col: 2}});
    expect(highModels).toHaveLength(3); expect(lowModels).toHaveLength(3);
    const highRect = getBoundsLayoutRect(layout, highModels[0].bounds)!, lowRect = getBoundsLayoutRect(layout, lowModels[0].bounds)!;
    const highSource = provider.createSource(highModels[0], highRect), lowSource = provider.createSource(lowModels[0], lowRect);
    expect(highSource).toMatchObject({displayText: "High heading", textClipRect: {left: 0, width: layout.columnBoundaries[1]}});
    expect(lowSource).toMatchObject({displayText: "Low heading", textClipRect: {left: 0, width: layout.columnBoundaries[2]}});
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: high, col: 1, input: ""}]})).status).toBe("committed");
    expect(provider.createSource(highModels[0], highRect)).toEqual(highSource);
    const next = createWorkbookCanvasCellSource(session.snapshot(), layout), nextModels = next.getReadModels({topLeft: {row: high, col: 0}, bottomRight: {row: high, col: 2}});
    expect(next.createSource(nextModels[0], highRect)?.textClipRect).toEqual({left: 0, width: layout.columnBoundaries[4]});
  } finally {session.dispose();}
});

it("styles calculated links and clears styling when the same label becomes plain",async()=>{
  const {FORMULA_FUNCTION_PACKS}=await import("@msheet/formula-packs-full-preset");
  const session=createWorkbookSession({rows:4,cols:4,formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
  try{
    expect((await session.execute({kind:'cells.write',sheetId,writes:[{row:0,col:0,input:'=HYPERLINK("https://example.test","Same")'}]})).status).toBe('committed');
    const snapshot=session.snapshot(),{layout}=createWorkbookGridWindowInput(snapshot),window={rowStart:0,rowEnd:0,colStart:0,colEnd:0};
    expect(buildWorkbookCanvasCells(snapshot,layout,window)[0]).toMatchObject({displayValue:'Same',textColor:DEFAULT_HYPERLINK_TEXT_COLOR,underline:true});
    expect((await session.execute({kind:'cells.write',sheetId,writes:[{row:0,col:0,input:'Same'}]})).status).toBe('committed');
    expect(buildWorkbookCanvasCells(session.snapshot(),layout,window)[0]).toMatchObject({displayValue:'Same',underline:false});
    expect(buildWorkbookCanvasCells(session.snapshot(),layout,window)[0].textColor).not.toBe(DEFAULT_HYPERLINK_TEXT_COLOR);
    expect(buildWorkbookCanvasCells(snapshot,layout,window)[0].underline).toBe(true);
  }finally{session.dispose();}
});

it("uses stored content for Excel overflow across fills, formatted blanks and hidden headers", async () => {
  const session = createWorkbookSession({rows: 9, cols: 3}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 8}, (_, row) => ({row, col: 0, input: "Long heading"})),
      {row: 1, col: 1, input: '=""'}, {row: 2, col: 1, input: "0"},
      {row: 3, col: 1, input: "0"}, {row: 6, col: 1, input: "'"},
      {row: 7, col: 1, input: "Header"}, {row: 8, col: 1, input: "9"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 0, col: 1, format: {bgColor: "#ffff00"}},
      {row: 2, col: 1, format: {displayFormat: "#"}},
      {row: 3, col: 1, format: {displayFormat: ";;;"}},
      {row: 4, col: 1, format: {displayFormat: "0.00"}},
      {row: 5, col: 1, format: {displayFormat: "yyyy-mm-dd"}},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "table.create", sheetId, name: "Hidden", start: {row: 7, col: 1}, end: {row: 8, col: 1}})).status).toBe("committed");
    expect((await session.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 7, colStart: 0, colEnd: 2});
    expect(cells).toHaveLength(24);
    expect(cells.filter(cell => cell.bounds.topLeft.col === 0).map(cell => cell.textClipRect)).toEqual([
      {left: 0, width: 300}, {left: 0, width: 100}, {left: 0, width: 100}, {left: 0, width: 100},
      {left: 0, width: 300}, {left: 0, width: 300}, {left: 0, width: 100}, {left: 0, width: 300},
    ]);
    expect(cells[1].backgroundColor).toBe("#ffff00");
    expect(cells[22].displayValue).toBe("");
  } finally {session.dispose();}
});
