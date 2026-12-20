import {describe, expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookRowHeightResolver, type WorkbookTextMeasurementViewModel} from "../workbook-row-height-resolver";
const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};

it("sizes distant multiline and large-font cells and restores cleared automatic rows through history", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 26}, error => {throw error;});
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({
    measureText: () => {throw Error("Unwrapped content uses renderer line metrics");}, yieldExecution: async () => {},
  }));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 999, col: 3, input: "hello\nworld"}, {row: 0, col: 0, input: "large text"}]},
      {kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range], format: {fontSize: 24}},
    ]})).status).toBe("committed");
    const expanded = session.snapshot().workbook.document();
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 41, 999: 44});
    expect(session.snapshot().history.undoDepth).toBe(1);
    await session.execute({kind: "cells.clearAll", sheetId: "sheet-1", ranges: [
      range, {start: {row: 999, col: 3}, end: {row: 999, col: 3}},
    ]});
    const cleared = session.snapshot().workbook.document();
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({});
    expect(cleared.results.automaticRows ?? []).toEqual([]);
    expect(session.snapshot().history.undoDepth).toBe(2);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(expanded);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(cleared);
  } finally {session.dispose();}
});

it("leaves blank formatted cells and ordinary single-line content at their default height", async () => {
  const session = createWorkbookSession({rows: 10000, cols: 26}, error => {throw error;});
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({
    measureText: () => {throw Error("No wrapped content requires browser measurement");}, yieldExecution: async () => {},
  }));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 10000}, (_, row) => ({row, col: 3, input: `A long but single-line value in row ${row}`}))},
      {kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range], format: {bgColor: "#ffffff"}},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({});
    expect(session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
    expect(session.snapshot().history.undoDepth).toBe(1);
  } finally {session.dispose();}
});

function setup() {
  const error = vi.fn(), session = createWorkbookSession({rows: 20, cols: 8}, error);
  const measureText = vi.fn((model: WorkbookTextMeasurementViewModel) => {
    const size = parseFloat(model.style.fontSize), lineHeight = parseFloat(model.style.lineHeight);
    const lines = model.text.split(/\r?\n/).reduce((count, text) => count + Math.max(1, Math.ceil(text.length * 8 * size / 13 / Math.max(1, parseFloat(model.style.width)))), 0);
    return {height: 12 + lines * lineHeight};
  });
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText, yieldExecution: async () => {}}));
  const execute = async (command: Parameters<typeof session.execute>[0]) => {
    const result = await session.execute(command); expect(result.status).toBe("committed"); return result;
  };
  const write = (input: string, row = 0, col = 0) => execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  const width = (size: number) => execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size}]});
  const format = (patch: Parameters<typeof session.formatSelection>[0]) => execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range], format: patch});
  const height = (row = 0) => session.snapshot().workbook.sheet("sheet-1").rowHeights[row];
  return {session, execute, write, width, format, height, measureText, error};
}

describe("current automatic row geometry", () => {
  it("expands and shrinks wrapped rows, restoring the absent default override", async () => {
    const {session, write, width, format, height} = setup();
    await write("hello world"); await width(48); expect(height()).toBeUndefined();
    const before = session.snapshot().history.undoDepth;
    await format({wrapStyle: "wrap"}); expect(height()).toBe(72);
    expect(session.snapshot().history.undoDepth).toBe(before + 1);
    await width(72); expect(height()).toBe(52);
    await format({wrapStyle: "overflow"}); expect(height()).toBeUndefined();
    session.dispose();
  });
  it("uses exact measured dimensions and provenance across undo, redo and a new branch", async () => {
    const {session, write, width, format, height} = setup();
    await write("hello world"); await width(48); await format({wrapStyle: "wrap"});
    const smallWidth = session.snapshot().workbook.document();
    await width(72); const largeWidth = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(smallWidth);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(largeWidth);
    await session.undo(); await format({wrapStyle: "overflow"});
    expect(height()).toBeUndefined(); expect(session.snapshot().history.redoDepth).toBe(0); session.dispose();
  });
  it("preserves a manual minimum and treats an explicit equal-size resize as manual", async () => {
    const {session, execute, write, width, format, height} = setup();
    await execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 60}]});
    await write("hello world"); await width(48); await format({wrapStyle: "wrap"}); expect(height()).toBe(72);
    await width(200); expect(height()).toBe(60);
    await width(48); expect(height()).toBe(72);
    await execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 72}]});
    await width(200); expect(height()).toBe(72);
    await session.undo(); await session.undo(); await width(200);
    expect(height()).toBe(60); session.dispose();
  });
  it.each(["\n", "\r\n", "\r"])("sizes multiline text with %j against the manual minimum", async separator => {
    const {session, execute, write, height, measureText} = setup();
    await execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 60}]});
    await write(["first", "second"].join(separator));
    expect(height()).toBe(60);
    await write(["first", "second", "third"].join(separator));
    expect(height()).toBe(64);
    await write("single line");
    expect(height()).toBe(60);
    expect(measureText).not.toHaveBeenCalled();
    session.dispose();
  });
  it("uses display text, effective conditional formatting and font size", async () => {
    const {session, write, execute, height} = setup();
    await write("=1+2");
    await execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [range],
      condition: {type: "cellValue", operator: "greaterThan", value: 2}, format: {fontSize: 24}}});
    expect(height()).toBe(41);
    await write("1"); expect(height()).toBeUndefined(); session.dispose();
  });
  it("measures horizontal merges once and skips multirow merges", async () => {
    const {session, execute, write, width, format, height, measureText} = setup();
    await width(48); await write("hello world"); await format({wrapStyle: "wrap"});
    await execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
    expect(measureText.mock.calls.at(-1)?.[0].availableTextWidth).toBe(48 + 100 - 8);
    expect(height()).toBe(32);
    await execute({kind: "cells.unmerge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}});
    await execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
    expect(height()).toBeUndefined();
    session.dispose();
  });
  it("does not expand rows for content in a hidden column", async () => {
    const {session, execute, write, width, format, height} = setup();
    await write("hello world"); await width(48); await format({wrapStyle: "wrap"});
    await execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "column", writes: [{index: 0, hidden: true}]});
    expect(height()).toBeUndefined();
    await execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "column", writes: [{index: 0, hidden: false}]});
    expect(height()).toBe(72); session.dispose();
  });
  it("keeps manual dimension intent in order inside a structural batch", async () => {
    const {session, execute, write, width, format, height} = setup();
    await write("hello world"); await width(48); await format({wrapStyle: "wrap"});
    await execute({kind: "workbook.batch", commands: [
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 72}]},
      {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1},
    ]});
    await width(200); expect(height(1)).toBe(72); expect(height()).toBeUndefined(); session.dispose();
  });
  it("tracks automatic bases through row insertion and restores the default after clearing", async () => {
    const {session, execute, write, width, format, height} = setup();
    await write("hello world"); await width(48); await format({wrapStyle: "wrap"});
    await execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
    expect(height(1)).toBe(72); expect(height(0)).toBeUndefined();
    await execute({kind: "cells.clearAll", sheetId: "sheet-1", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    expect(height(1)).toBeUndefined(); session.dispose();
  });
});

it("shrinks a duplicated sheet to its own copied minimum and restores it through history", async () => {
  const {session, execute, write, width, format} = setup();
  await execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 40}]});
  await write("hello world"); await width(48); await format({wrapStyle: "wrap"});
  await execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null});
  const copied = session.snapshot().workbook.document();
  expect(copied.results.automaticRows).toContainEqual({sheetId: "sheet-2", row: 0, baseSize: 40, size: 72});
  await execute({kind: "sheet.setDimensions", sheetId: "sheet-2", axis: "column", writes: [{index: 0, size: 200}]});
  expect(session.snapshot().workbook.sheet("sheet-2").rowHeights[0]).toBe(40);
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(72);
  const shrunk = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(copied);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(shrunk); session.dispose();
});

it.each(["range.copy", "range.move"] as const)("%s keeps minimums with row dimensions, not transferred cell content", async kind => {
  const {session, execute, write, width, format} = setup();
  await execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 40}, {index: 1, size: 60}]});
  await write("hello world"); await width(48); await format({wrapStyle: "wrap"});
  await execute({kind, sourceSheetId: "sheet-1", sourceRange: range, targetSheetId: "sheet-1", targetStart: {row: 1, col: 0}});
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[1]).toBe(72);
  expect(session.snapshot().workbook.document().results.automaticRows).toContainEqual({sheetId: "sheet-1", row: 1, baseSize: 60, size: 72});
  await width(200);
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(40);
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[1]).toBe(60); session.dispose();
});

it.each([{format: {wrapStyle: "wrap" as const}, expected: 60}, {format: {fontSize: 24}, expected: 41}])(
  "measures inherited row height for $format with no own format", async ({format, expected}) => {
    const seed = createWorkbookSession({rows: 20, cols: 3}, () => {});
    const document = seed.snapshot().workbook.document(); seed.dispose();
    const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
      columnFormats: [{start: 1, end: 1, format}],
    }}}, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const session = loaded.session;
    session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: () => ({height: 60}), yieldExecution: async () => {}}));
    try {
      expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "long text to measure under the column format"}]})).status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.format).toBeUndefined();
      expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({1: expected});
      expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 1, baseSize: null, size: expected}]);
    } finally {session.dispose();}
  });

it.each([
  {name: "whole column font", ranges: [{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}], format: {fontSize: 20}, expected: 35},
  {name: "beyond-grid wrapping", ranges: [{start: {row: 10, col: 2}, end: {row: 1048575, col: 2}},
    {start: {row: 1999, col: 0}, end: {row: 1999, col: 16383}}], format: {wrapStyle: "wrap" as const}, expected: 60},
])("commits edits and measures in-grid rows under $name CF", async ({ranges, format, expected}) => {
  const session = createWorkbookSession({rows: 100, cols: 26}, error => {throw error;});
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: () => ({height: 60}), yieldExecution: async () => {}}));
  try {
    expect((await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges,
      condition: {type: "cellValue", operator: "greaterThan", value: 5}, format}})).status).toBe("committed");
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 2, input: "9"}]})).status).toBe("committed");
    const workbook = session.snapshot().workbook;
    expect(workbook.cell("sheet-1", {row: 10, col: 2})?.value).toEqual({kind: "number", value: 9});
    expect(workbook.sheet("sheet-1").rowHeights).toEqual({10: expected});
    expect(workbook.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 10, baseSize: null, size: expected}]);
    expect(workbook.sheet("sheet-1").conditionalFormats?.map(rule => rule.ranges)).toEqual([ranges]);
    expect(session.snapshot().history.undoDepth).toBe(2);
  } finally {session.dispose();}
});


it("retains multiline automatic-height provenance across zoom and restores the default after clearing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, error => {throw error;});
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({
    measureText: () => {throw Error("Unwrapped content uses renderer line metrics");}, yieldExecution: async () => {},
  }));
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "hello\nworld"}]});
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 44});
    expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: null, size: 44}]);
    expect((await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 80})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 44});
    expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: null, size: 44}]);
    await session.execute({kind: "cells.clearContent", sheetId: "sheet-1", ranges: [range]});
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({});
    expect(session.snapshot().workbook.sheet("sheet-1").defaultRowHeight).toBe(24);
    expect(session.snapshot().workbook.document().results).not.toHaveProperty("automaticRows");
    expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
  } finally {session.dispose();}
});

it.each([
  {name: "right", align: "right", input: "iiiiiiiiiiiiiiiiiiii", width: 68, height: 64},
  {name: "centre", align: "center", input: "iiiiiiiiiiiiiiiiiiii", width: 92, height: 44},
  {name: "General number", align: undefined, input: "9", width: 92, height: 44},
  {name: "left", align: "left", input: "iiiiiiiiiiiiiiiiiiii", width: 68, height: 64},
] as const)("reserves indent only for the applicable alignment in automatic rows: $name", async ({align, input, width, height}) => {
  const session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  const measured: {available: number; cssWidth: string}[] = [];
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({yieldExecution: async () => {}, measureText: model => {
    measured.push({available: model.availableTextWidth, cssWidth: model.style.width});
    return {height: Math.ceil(model.text.length * 8 / parseFloat(model.style.width)) * parseFloat(model.style.lineHeight)
      + parseFloat(model.style.paddingTop) + parseFloat(model.style.paddingBottom)};
  }}));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {
        align, indent: 2, wrapStyle: "wrap", displayFormat: '"iiiiiiiiiiiiiiiiiiii"',
      }}]},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: height});
    expect(measured).toEqual([{available: width, cssWidth: `${width}px`}]);
    expect(session.snapshot().workbook.document().results.automaticRows).toEqual([
      {sheetId: "sheet-1", row: 0, baseSize: null, size: height},
    ]);
  } finally {session.dispose();}
});
