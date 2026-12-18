import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";

it("measures formatted text with natural width and current font, independent of manual width", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "12.5"}]});
  await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {displayFormat: "0.00", bold: true, fontSize: 18}}]});
  const measureText = vi.fn(() => ({width: 83.2, height: 30}));
  await session.autoFitHeader("column", 0, createWorkbookHeaderAutoFitResolver({measureText, yieldExecution: async () => {}}));
  expect(measureText).toHaveBeenCalledWith(expect.objectContaining({text: "12.50", wrapStyle: "overflow", style: expect.objectContaining({width: "max-content", fontSize: "18px", fontWeight: "700"})}));
  expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(84); session.dispose();
});

it("uses available width for wrapped rows and ignores spans along the fitted axis", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "wrapped"}]});
  await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {wrapStyle: "wrap"}}]});
  await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "discard"});
  const measureText = vi.fn(() => ({width: 200, height: 44.2})), resolver = createWorkbookHeaderAutoFitResolver({measureText, yieldExecution: async () => {}});
  await session.autoFitHeader("column", 0, resolver); expect(measureText).not.toHaveBeenCalled();
  await session.autoFitHeader("row", 0, resolver);
  expect(measureText).toHaveBeenCalledWith(expect.objectContaining({availableTextWidth: 192, wrapStyle: "wrap"}));
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(45); session.dispose();
});

it("preserves dimensions when host measurement is unavailable and rejects invalid measurements", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "text"}]});
  await session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 250}]});
  await session.autoFitHeader("column", 0, createWorkbookHeaderAutoFitResolver({measureText: () => null, yieldExecution: async () => {}}));
  expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(250);
  await expect(session.autoFitHeader("column", 0, createWorkbookHeaderAutoFitResolver({measureText: () => ({width: Infinity, height: 24}), yieldExecution: async () => {}}))).rejects.toThrow("Invalid auto-fit");
  session.dispose();
});

it("yields during large measurements and cancels without partial dimensions", async () => {
  const session = createWorkbookSession({rows: 200, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 200}, (_, row) => ({row, col: 0, input: `row ${row}`}))});
  const yieldExecution = vi.fn(async () => {session.cancelHeaderAutoFit();});
  const before = session.snapshot().history.undoDepth;
  const result = await session.autoFitHeader("column", 0, createWorkbookHeaderAutoFitResolver({measureText: () => ({width: 80, height: 24}), yieldExecution}));
  expect(result.status).toBe("unchanged"); expect(yieldExecution).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({});
  expect(session.snapshot().history.undoDepth).toBe(before); session.dispose();
});

it("auto-fits fill-free text only for both column width and row height", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1235"}, {row: 1, col: 1, input: "1235"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {displayFormat: "*-0"}}, {row: 1, col: 1, format: {displayFormat: "0"}}]},
    ]})).status).toBe("committed");
    const text: string[] = [];
    const resolver = createWorkbookHeaderAutoFitResolver({measureText: model => {
      text.push(model.text); return {width: model.text.length * 8 + 8, height: 20};
    }, yieldExecution: async () => {}});
    await session.autoFitHeader("column", 0, resolver); await session.autoFitHeader("column", 1, resolver);
    await session.autoFitHeader("row", 0, resolver); await session.autoFitHeader("row", 1, resolver);
    expect(text).toEqual(["1235", "1235", "1235", "1235"]);
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({0: 40, 1: 40});
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 24, 1: 24});
  } finally {session.dispose();}
});
