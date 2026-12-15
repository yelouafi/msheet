import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, loadWorkbookRuntime, type WorkbookRangeCopySource} from "../index";
import {readRangeCopySource} from "../range-copy-source";
const id = "sheet-1", other = "sheet-2";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const selected = area(1, 0, 5, 2); // Excel A2:C6
async function fixture(rows = 40) {
  const runtime = createWorkbookRuntime({rows, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 0, col: 0, input: "h"}, {row: 0, col: 1, input: "b"}, {row: 0, col: 2, input: "c"},
    ...["x", "y", "x", "y", "x"].flatMap((input, index) => [
      {row: index + 1, col: 0, input}, {row: index + 1, col: 1, input: String(20 + index * 10)},
      {row: index + 1, col: 2, input: `=B${index + 2}+1`},
    ]),
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 5, 2), criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
  return runtime;
}
type Runtime = Awaited<ReturnType<typeof fixture>>;
const copy = (runtime: Runtime, range = selected) => runtime.snapshot().captureRange(id, range, {visibleCellsInFilterMode: true});
const paste = (runtime: Runtime, source: WorkbookRangeCopySource, row = 9, col = 0, sheetId = other) => runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row, col}});
const inputs = (runtime: Runtime, range = area(9, 0, 11, 2), sheetId = other) => runtime.snapshot().cells(sheetId, range).map(({row, col, cell}) => [row, col, cell.input]);

it("unfiltered multi-area copy gives each area its own calculation budget", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 1, col: 1, input: "11"}, {row: 3, col: 1, input: "33"}, {row: 5, col: 1, input: "55"},
    ]})).status).toBe("committed");
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxExpressionSteps: 2}}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot(), ranges = [area(1, 1), area(3, 1), area(5, 1)];
      const contents = (sources: readonly WorkbookRangeCopySource[]) => sources.map(source => exportWorkbookRangeDocument(source).sheet.cells.map(cell => cell.data.content));
      const expected = [
        [{kind: "literal", input: "11", value: {kind: "number", value: 11}, source: {kind: "number", fractionDigits: 0, isPercent: false}}],
        [{kind: "literal", input: "33", value: {kind: "number", value: 33}, source: {kind: "number", fractionDigits: 0, isPercent: false}}],
        [{kind: "literal", input: "55", value: {kind: "number", value: 55}, source: {kind: "number", fractionDigits: 0, isPercent: false}}],
      ];
      expect(contents(ranges.map(range => snapshot.captureRange(id, range)))).toEqual(expected);
      const sources = snapshot.captureCopyRanges(id, ranges);
      expect(sources.map(source => source.range)).toEqual([area(1, 1), area(3, 1), area(5, 1)]);
      expect(contents(sources)).toEqual(expected);
      expect(loaded.runtime.snapshot()).toBe(snapshot);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("T-FA packs visible rows as values with formats and exact paste undo/redo", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 3, col: 1, format: {bold: true, displayFormat: "0.00"}}]});
    const token = copy(runtime), before = runtime.snapshot().document();
    expect(token).toMatchObject({range: area(1, 0, 3, 2), rows: 3, cols: 3,
      visibleSource: {rows: [{start: 1, end: 1}, {start: 3, end: 3}, {start: 5, end: 5}], cols: [{start: 0, end: 2}]}});
    expect(token.axis).toBeUndefined();
    const result = await paste(runtime, token, 9, 4, id); // FA: E10:G12 on Sheet1
    expect(result.status).toBe("committed");
    expect(inputs(runtime, area(9, 4, 11, 6), id)).toEqual([
      [9, 4, "x"], [9, 5, "20"], [9, 6, "21"], [10, 4, "x"], [10, 5, "40"], [10, 6, "41"], [11, 4, "x"], [11, 5, "60"], [11, 6, "61"],
    ]);
    expect(runtime.snapshot().authoredFormat(id, {row: 10, col: 5})).toEqual({bold: true, displayFormat: "0.00"});
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Expected paste");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("T-FB skips manually hidden rows as well as filter-hidden rows", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 3, hidden: true}]});
    const source = copy(runtime); expect(source.rows).toBe(2);
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime)).toEqual([[9, 0, "x"], [9, 1, "20"], [9, 2, "21"], [10, 0, "x"], [10, 1, "60"], [10, 2, "61"]]);
  } finally {runtime.dispose();}
});

it("T-FC/G1 filter mode applies outside the filter range; clearing criteria restores ordinary formulas", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 6, col: 0, input: "p"}, {row: 7, col: 0, input: "=1+2"}, {row: 8, col: 0, input: "r"}]});
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 7, hidden: true}]});
    expect((await paste(runtime, copy(runtime, area(6, 0, 8, 0)))).status).toBe("committed");
    expect(inputs(runtime)).toEqual([[9, 0, "p"], [10, 0, "r"]]);
    expect((await paste(runtime, copy(runtime, area(4, 0, 7, 0)), 14)).status).toBe("committed");
    expect(inputs(runtime, area(14, 0, 15, 0))).toEqual([[14, 0, "x"], [15, 0, "p"]]);
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {}});
    const source = copy(runtime, area(6, 0, 8, 0)); expect(source.visibleSource).toBeUndefined(); expect(source.rows).toBe(3);
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime)).toEqual([[9, 0, "p"], [10, 0, "=1+2"], [11, 0, "r"]]);
    expect((await paste(runtime, copy(runtime))).status).toBe("committed");
    expect(inputs(runtime, area(9, 2, 13, 2))).toEqual([[9, 2, "=B10+1"], [10, 2, "=B11+1"], [11, 2, "=B12+1"], [12, 2, "=B13+1"], [13, 2, "=B14+1"]]);
  } finally {runtime.dispose();}
});

it.each([
  ["T-G2", area(1, 0, 1, 2), 1, [[9, 2, "=B10+1"]]],
  ["T-G3", area(1, 0, 2, 2), 1, [[9, 2, "=B10+1"]]],
  ["T-G5", area(5, 0, 6, 2), 2, [[9, 2, "=B10+1"], [10, 2, "=B10*2"]]],
] as const)("%s keeps relative formulas in a single visible rectangle", async (_name, range, rows, expected) => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 6, col: 2, input: "=B6*2"}]});
    const source = copy(runtime, range); expect(source.rows).toBe(rows); expect(source.axis).toBeUndefined(); expect(source.visibleSource).toBeUndefined();
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime, area(9, 2, 9 + rows - 1, 2))).toEqual(expected);
  } finally {runtime.dispose();}
});

it("T-FE packs hidden columns and H3 pastes the finite capture on the same sheet", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]});
    const source = copy(runtime); expect(source.cols).toBe(2);
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime)).toEqual([[9, 0, "x"], [9, 1, "21"], [10, 0, "x"], [10, 1, "41"], [11, 0, "x"], [11, 1, "61"]]);
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: false}]});
    expect((await paste(runtime, copy(runtime, area(1, 1, 5, 2)), 19, 1, id)).status).toBe("committed");
    expect(inputs(runtime, area(19, 1, 21, 2), id)).toEqual([[19, 1, "20"], [19, 2, "21"], [20, 1, "40"], [20, 2, "41"], [21, 1, "60"], [21, 2, "61"]]);
  } finally {runtime.dispose();}
});

it("packed Column widths paste carries only visible stored widths without a NaN key", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [
      {index: 0, size: 110}, {index: 1, size: 999}, {index: 2, size: 230},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setDimensions", sheetId: other, axis: "column", writes: [
      {index: 4, size: 444}, {index: 5, size: 555}, {index: 6, size: 666},
    ]})).status).toBe("committed");
    const source = copy(runtime);
    expect(source).toMatchObject({rows: 3, cols: 2, range: area(1, 0, 3, 1)});
    expect(exportWorkbookRangeDocument(source).sheet.columnWidths).toEqual({0: 110, 1: 230});
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: other, targetRange: area(9, 4),
      options: {mode: "column-width", operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(other).columnWidths).toEqual({4: 110, 5: 230, 6: 666});
    expect(runtime.snapshot().document().sheets[other].cells).toEqual([]);
  } finally {runtime.dispose();}
});

it("T-G4 whole rows become finite without heights, hidden flags or outlines", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "row", writes: [{index: 1, size: 44}]});
    await runtime.execute({kind: "outline.create", sheetId: id, axis: "row", start: 1, end: 3, collapsed: false});
    const source = copy(runtime, area(1, 0, 5, 16383)); expect(source).toMatchObject({rows: 3, cols: 10}); expect(source.axis).toBeUndefined();
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime)).toEqual([[9, 0, "x"], [9, 1, "20"], [9, 2, "21"], [10, 0, "x"], [10, 1, "40"], [10, 2, "41"], [11, 0, "x"], [11, 1, "60"], [11, 2, "61"]]);
    const sheet = runtime.snapshot().document().sheets[other]; expect(sheet.rowHeights).toEqual({}); expect(sheet.hiddenRows ?? {}).toEqual({}); expect(sheet.rowGroups ?? []).toEqual([]);
  } finally {runtime.dispose();}
});

it("T-H2 whole-column capture stays sparse on 1,048,576 rows and carries widths only for Paste Special", async () => {
  const runtime = await fixture(1048576);
  try {
    await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 215}]});
    const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(doc, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxCellReads: 1000, maxMaterializedCells: 1000, maxExpressionSteps: 2000}}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const source = copy(loaded.runtime, area(0, 2, 1048575, 2));
      expect(source).toMatchObject({rows: 1048574, cols: 1}); expect(source.axis).toBeUndefined();
      expect(exportWorkbookRangeDocument(source).sheet.cells).toHaveLength(4);
      expect((await paste(loaded.runtime, source, 0, 4)).status).toBe("committed");
      expect(inputs(loaded.runtime, area(0, 4, 5, 4))).toEqual([[0, 4, "c"], [1, 4, "21"], [2, 4, "41"], [3, 4, "61"]]);
      expect(loaded.runtime.snapshot().document().sheets[other].columnWidths).toEqual({});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("T-J carries owner borders, authored hyperlinks and DV/CF, drops notes and threads; merged original bounds reject", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 1, col: 1, note: {author: "Ada", text: "private note"}, commentThread: {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}], comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2024-01-01T00:00:00.000Z", text: "thread"}]}, hyperlink: {kind: "external", target: "https://example.com"}}]})).status).toBe("committed");
    await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [selected], allowBlank: true, invalidBehavior: "warn", condition: {kind: "boolean"}}});
    await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [selected], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}});
    await runtime.execute({kind: "cells.borders", sheetId: id, writes: [
      {row: 1, col: 1, side: "bottom", style: {color: "#ff0000"}}, {row: 3, col: 1, side: "top", style: {color: "#00ff00"}},
      {row: 2, col: 2, side: "bottom", style: {color: "#0000ff"}},
    ]});
    const source = copy(runtime), captured = readRangeCopySource(source);
    expect(captured.sheet.dataValidationRules).toHaveLength(1); expect(captured.sheet.conditionalFormats).toHaveLength(1);
    expect(captured.sheet.dataValidationRules![0].ranges).toEqual([area(1, 0, 3, 2)]);
    expect(captured.sheet.conditionalFormats![0].ranges).toEqual([area(1, 0, 3, 2)]);
    expect(Object.keys(captured.sheet.borderEdges)).toEqual(["h:2:1"]);
    expect(captured.sheet.borderEdges["h:2:1"]).toMatchObject({start: {style: {color: "#ff0000"}}, end: {style: {color: "#00ff00"}}});
    expect(captured.sheet.borderEdges["h:2:1"].start!.order).toBeLessThan(captured.sheet.borderEdges["h:2:1"].end!.order);
    expect((await paste(runtime, importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(source)))))).status).toBe("committed");
    expect(Object.keys(runtime.snapshot().sheet(other).borderEdges)).toEqual(["h:10:1"]);
    expect(runtime.snapshot().sheet(other).borderEdges["h:10:1"]).toMatchObject({start: {style: {color: "#ff0000"}}, end: {style: {color: "#00ff00"}}});
    expect(runtime.snapshot().cell(other, {row: 9, col: 1})).toMatchObject({hyperlink: {kind: "external", target: "https://example.com"}});
    expect(runtime.snapshot().cell(other, {row: 9, col: 1})?.note).toBeUndefined(); expect(runtime.snapshot().cell(other, {row: 9, col: 1})?.commentThread).toBeUndefined();
    expect(runtime.snapshot().document().sheets[other].dataValidationRules).toHaveLength(1); expect(runtime.snapshot().document().sheets[other].conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().document().sheets[other].dataValidationRules![0].ranges).toEqual([area(9, 0, 11, 2)]);
    expect(runtime.snapshot().document().sheets[other].conditionalFormats![0].ranges).toEqual([area(9, 0, 11, 2)]);
    const ordinary = readRangeCopySource(copy(runtime, area(1, 0, 1, 2))); expect(ordinary.sheet.dataValidationRules).toHaveLength(1); expect(ordinary.sheet.conditionalFormats).toHaveLength(1);
    await runtime.execute({kind: "cells.merge", sheetId: id, range: area(2, 0, 2, 1), mode: "all", coveredContent: "discard"});
    expect(() => copy(runtime)).toThrow("Range copy intersects merged cells.");
  } finally {runtime.dispose();}
});

it("packed typed literals preserve dates, percent, TEXT and errors; hidden-anchor spill children retain 2 and 4", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 1, col: 1, input: "=DATE(2024,1,2)"}, {row: 3, col: 1, input: "=1/2"}, {row: 5, col: 1, input: '=TEXT(1,"000")'},
      {row: 1, col: 2, input: "=1/0"}, {row: 2, col: 3, input: "=SEQUENCE(5)"},
    ]});
    await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 1, col: 1, format: {displayFormat: "yyyy-mm-dd"}}, {row: 3, col: 1, format: {displayFormat: "0%"}}]});
    const ordinary = runtime.snapshot().captureRange(id, area(1, 1, 5, 1));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [ordinary], targetSheetId: other, targetRange: area(9, 4, 13, 4), options: {mode: "values", operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    expect([9, 10, 11, 12, 13].map(row => runtime.snapshot().cellEditorInput(other, {row, col: 4}))).toEqual(["45293", "30", "0.5", "50", "'001"]);
    expect((await paste(runtime, copy(runtime, area(1, 1, 5, 3)))).status).toBe("committed");
    expect(inputs(runtime, area(9, 0, 11, 2))).toEqual([[9, 0, "45293"], [9, 1, "#DIV/0!"], [10, 0, "0.5"], [10, 1, "1.5"], [10, 2, "2"], [11, 0, "001"], [11, 1, "2"], [11, 2, "4"]]);
    const cells = runtime.snapshot().document().sheets[other].cells;
    expect([9, 10, 11].map(row => cells.find(c => c.row === row && c.col === 0)?.data.content)).toEqual([
      {kind: "literal", input: "45293", value: {kind: "number", value: 45293}},
      {kind: "literal", input: "0.5", value: {kind: "number", value: 0.5}},
      {kind: "literal", input: "001", value: "001"},
    ]);
    for (const [packedRow, ordinaryRow] of [[9, 9], [10, 11], [11, 13]]) expect(cells.find(c => c.row === packedRow && c.col === 0)?.data.content)
      .toEqual(cells.find(c => c.row === ordinaryRow && c.col === 4)?.data.content);
    expect(runtime.snapshot().cell(other, {row: 9, col: 1})?.value).toMatchObject({kind: "error", type: "#DIV/0!"});
    await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ","}});
    expect([9, 10, 11].map(row => runtime.snapshot().cellEditorInput(other, {row, col: 0}))).toEqual(["2/1/2024", "50%", "'001"]);
  } finally {runtime.dispose();}
});

it("Paste Special formula and spill child equal packed filtered authored content", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 1, col: 3, input: "=1/3"}, {row: 2, col: 3, input: "={0;1}/3"},
    ]});
    await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 1, col: 3, format: {displayFormat: "0.00"}}, {row: 3, col: 3, format: {displayFormat: "0.00"}}]});
    for (const [sourceRow, targetRow] of [[1, 9], [3, 10]]) {
      expect((await runtime.execute({kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(id, area(sourceRow, 3))], targetSheetId: other, targetRange: area(targetRow, 4),
        options: {mode: "values", operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    }
    expect((await paste(runtime, copy(runtime, area(1, 3, 5, 3)))).status).toBe("committed");
    const cells = runtime.snapshot().document().sheets[other].cells;
    const contents = cells.filter(c => c.col === 4 || c.col === 0 && c.row <= 10).map(c => c.data.content);
    expect(contents).toHaveLength(4);
    expect(contents).toEqual(Array(4).fill({kind: "literal", input: "0.3333333333333333", value: {kind: "number", value: 0.3333333333333333}}));
  } finally {runtime.dispose();}
});

it("converted HYPERLINK formulas export/import as literals without formula hyperlink context", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 1, input: '=HYPERLINK("https://example.com","Link")'}]});
    const doc = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(copy(runtime))));
    expect(doc.colorContext.formulaHyperlinkCells).toBeUndefined(); expect(doc.visibleSource).toBeUndefined();
    expect((await paste(runtime, importWorkbookRangeDocument(doc))).status).toBe("committed");
    expect(inputs(runtime, area(9, 1, 11, 2))).toEqual([[9, 1, "Link"], [9, 2, "#VALUE!"], [10, 1, "40"], [10, 2, "41"], [11, 1, "60"], [11, 2, "61"]]);
    expect(runtime.snapshot().cell(other, {row: 9, col: 1})?.hyperlink).toBeUndefined();
  } finally {runtime.dispose();}
});

it("column-format inheritance includes blank cells in packed finite copies", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: ""}, {row: 3, col: 2, input: ""}, {row: 5, col: 2, input: ""}]});
    await runtime.execute({kind: "cells.formatRanges", sheetId: id, ranges: [area(0, 2, 1048575, 2)], format: {bold: true}});
    expect((await paste(runtime, copy(runtime, area(1, 2, 5, 2)))).status).toBe("committed");
    expect([9, 10, 11].map(row => runtime.snapshot().authoredFormat(other, {row, col: 0}))).toEqual([{bold: true}, {bold: true}, {bold: true}]);
    expect(runtime.snapshot().document().sheets[other].columnFormats).toBeUndefined();
    expect(runtime.snapshot().cells(other, area(9, 0, 11, 0))).toHaveLength(3);
  } finally {runtime.dispose();}
});

it("K1 criteria hiding nothing still skip manual lanes; K2 tables count only with a visible header", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {0: {type: "notEquals", value: "zzz"}}});
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 3, hidden: true}]});
    expect(runtime.snapshot().sheet(id).filteredRows).toEqual({});
    const source = copy(runtime); expect(source.rows).toBe(4); expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime, area(9, 2, 12, 2))).toEqual([[9, 2, "21"], [10, 2, "31"], [11, 2, "51"], [12, 2, "61"]]);
    await runtime.execute({kind: "filter.remove", target: {kind: "range", sheetId: id}});
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 3, hidden: false}]});
    await runtime.execute({kind: "table.create", sheetId: id, ...area(0, 0, 5, 2)});
    await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId: id, tableId: "table-1"}, criteria: {0: {type: "equals", value: "x"}}});
    expect(copy(runtime).rows).toBe(3);
    await runtime.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
    const plain = copy(runtime); expect(plain.rows).toBe(5); expect(plain.visibleSource).toBeUndefined();
  } finally {runtime.dispose();}
});

it("header-only filter with a criterion is not filter mode and copies hidden rows with formulas", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 0, 2),
      hasHeaders: true, criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 3, hidden: true}]})).status).toBe("committed");
    expect(runtime.snapshot().sheet(id).filteredRows).toEqual({});
    const source = copy(runtime);
    expect(source.range).toEqual(selected); expect(source.rows).toBe(5); expect(source.visibleSource).toBeUndefined();
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime, area(9, 2, 13, 2))).toEqual([
      [9, 2, "=B10+1"], [10, 2, "=B11+1"], [11, 2, "=B12+1"], [12, 2, "=B13+1"], [13, 2, "=B14+1"],
    ]);
  } finally {runtime.dispose();}
});

it("collapsed row and column outlines exclude their lanes from packed copy", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "outline.create", sheetId: id, axis: "row", start: 3, end: 3, collapsed: true})).status).toBe("committed");
    expect((await runtime.execute({kind: "outline.create", sheetId: id, axis: "column", start: 1, end: 1, collapsed: true})).status).toBe("committed");
    const source = copy(runtime); expect(source).toMatchObject({rows: 2, cols: 2});
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(inputs(runtime)).toEqual([[9, 0, "x"], [9, 1, "21"], [10, 0, "x"], [10, 1, "61"]]);
  } finally {runtime.dispose();}
});

it("whole-axis copy with one visible block is finite with formulas; unfiltered copy keeps axis intent", async () => {
  const runtime = await fixture(6);
  try {
    // C4:C6 alone remains after hiding C1:C3 (Excel coordinates).
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {0: {type: "notEquals", value: "zzz"}}});
    const ordinary = copy(runtime, area(0, 2, 1048575, 2));
    expect(ordinary.axis).toBeUndefined(); expect(ordinary.rows).toBe(6); expect(ordinary.visibleSource).toBeUndefined();
    await runtime.execute({kind: "outline.create", sheetId: id, axis: "row", start: 0, end: 2, collapsed: true});
    const finite = copy(runtime, area(0, 2, 1048575, 2));
    expect(finite.range).toEqual(area(3, 2, 5, 2)); expect(finite.rows).toBe(3); expect(finite.axis).toBeUndefined(); expect(finite.visibleSource).toBeUndefined();
    expect((await paste(runtime, finite)).status).toBe("committed");
    expect(inputs(runtime, area(9, 0, 11, 0))).toEqual([[9, 0, "=#REF!+1"], [10, 0, "=#REF!+1"], [11, 0, "=#REF!+1"]]);
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {}});
    expect(copy(runtime, area(0, 2, 1048575, 2)).axis).toBe("columns");
  } finally {runtime.dispose();}
});

it("worksheet-sized single visible block keeps finite capture semantics", async () => {
  const runtime = await fixture(1048576);
  try {
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {0: {type: "notEquals", value: "zzz"}}});
    await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 215}]});
    const source = copy(runtime, area(0, 2, 1048575, 2));
    expect(source.range).toEqual(area(0, 2, 1048575, 2)); expect(source.rows).toBe(1048576);
    expect(source.axis).toBeUndefined(); expect(source.visibleSource).toBeUndefined();
    expect((await paste(runtime, source, 0, 4)).status).toBe("committed");
    expect(inputs(runtime, area(0, 4, 5, 4))).toEqual([[0, 4, "c"], [1, 4, "=D2+1"], [2, 4, "=D3+1"], [3, 4, "=D4+1"], [4, 4, "=D5+1"], [5, 4, "=D6+1"]]);
    expect(runtime.snapshot().sheet(other).columnWidths).toEqual({});
  } finally {runtime.dispose();}
});

it("FD accepted cut outside the filter moves hidden rows and keeps formulas; cross-sheet filter cut remains rejected", async () => {
  const runtime = await fixture();
  try {
    expect(runtime.snapshot().captureRange(id, selected).rows).toBe(5);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "range.move", sourceSheetId: id, sourceRange: selected, targetSheetId: other, targetStart: {row: 9, col: 0}})).toMatchObject({status: "rejected", code: "invalidRangeMove", message: "Worksheet filter moves require source and destination wholly inside the same filter body; headers, totals, boundary crossings and cross-sheet moves are unsupported."});
    expect(runtime.snapshot()).toBe(before);
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 6, col: 0, input: "=B7+1"}, {row: 7, col: 0, input: "=B8+1"}, {row: 8, col: 0, input: "=B9+1"}]});
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 7, hidden: true}]});
    expect((await runtime.execute({kind: "range.move", sourceSheetId: id, sourceRange: area(6, 0, 8, 0), targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    expect(inputs(runtime, area(9, 0, 12, 0))).toEqual([[9, 0, "=Sheet1!B7+1"], [10, 0, "=Sheet1!B8+1"], [11, 0, "=Sheet1!B9+1"]]);
    expect(runtime.snapshot().cells(id, area(6, 0, 8, 0))).toHaveLength(0);
    expect(runtime.snapshot().sheet(id).hiddenRows).toEqual({7: true});
    expect(runtime.snapshot().sheet(id).filteredRows).toEqual({2: true, 4: true});
  } finally {runtime.dispose();}
});


it.each(["row", "column"] as const)("FC1 canonical %s-format runs survive packed portable paste", async axis => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId: id,
      ranges: [axis === "row" ? area(1, 0, 5, 16383) : area(0, 0, 1048575, 2)], format: {bold: true}})).status).toBe("committed");
    if (axis === "column") expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(copy(runtime))));
    const imported = importWorkbookRangeDocument(document);
    expect(document.axisFormats).toEqual(axis === "row" ? {rowFormats: [{start: 0, end: 2, format: {bold: true}}]}
      : {columnFormats: [{start: 0, end: 1, format: {bold: true}}]});
    expect((await paste(runtime, imported)).status).toBe("committed");
    const formats = runtime.snapshot().formats(other, axis === "row" ? area(9, 0, 11, 2) : area(9, 0, 11, 1));
    expect(formats.map(({format}) => format?.bold)).toEqual(axis === "row" ? [true, true, true, true, true, true, true, true, true] : [true, true, true, true, true, true]);
  } finally {runtime.dispose();}
});

it("FC1 packed formula content and values stay exact through ordinary, Values and portable paste", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 1, col: 1, input: "=0.12345"}, {row: 3, col: 1, input: "=0.23456"}, {row: 5, col: 1, input: "=DATE(2024,1,2)"},
      {row: 1, col: 2, input: '=TEXT(1,"000")'}, {row: 3, col: 2, input: '="TRUE"'}, {row: 5, col: 2, input: '="=1+2"'},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [
      {row: 1, col: 1, format: {displayFormat: "0%"}}, {row: 3, col: 1, format: {displayFormat: "0%"}},
      {row: 5, col: 1, format: {displayFormat: "yyyy-mm-dd"}},
    ]})).status).toBe("committed");
    const token = copy(runtime, area(1, 1, 5, 2)), document = exportWorkbookRangeDocument(token);
    const expected = [
      {kind: "literal", input: "0.12345", value: {kind: "number", value: 0.12345}}, {kind: "literal", input: "001", value: "001"},
      {kind: "literal", input: "0.23456", value: {kind: "number", value: 0.23456}}, {kind: "literal", input: "TRUE", value: "TRUE"},
      {kind: "literal", input: "45293", value: {kind: "number", value: 45293}}, {kind: "literal", input: "=1+2", value: "=1+2"},
    ];
    const values = [{kind: "number", value: 0.12345}, "001", {kind: "number", value: 0.23456}, "TRUE", {kind: "number", value: 45293}, "=1+2"];
    expect([...document.sheet.cells].sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data.content)).toEqual(expected);
    expect(document.values && [...document.values].sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data)).toEqual(values);
    expect((await paste(runtime, token)).status).toBe("committed");
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [token], targetSheetId: other, targetRange: area(9, 3, 11, 4),
      options: {mode: "values", operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    const imported = importWorkbookRangeDocument(JSON.parse(JSON.stringify(document)));
    expect([...exportWorkbookRangeDocument(imported).sheet.cells].sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data.content)).toEqual(expected);
    expect([...exportWorkbookRangeDocument(imported).values!].sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data)).toEqual(values);
    expect((await paste(runtime, imported, 9, 6)).status).toBe("committed");
    for (const col of [0, 3, 6]) {
      const cells = runtime.snapshot().document().sheets[other].cells.filter(cell => cell.row >= 9 && cell.row <= 11 && cell.col >= col && cell.col <= col + 1);
      expect(cells.sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data.content)).toEqual(expected);
      expect(runtime.snapshot().cells(other, area(9, col, 11, col + 1)).map(({cell}) => cell.value)).toEqual(values);
    }
    for (const col of [0, 6]) {
      expect([9, 10, 11].map(row => runtime.snapshot().authoredFormat(other, {row, col}))).toEqual([
        {displayFormat: "0%"}, {displayFormat: "0%"}, {displayFormat: "yyyy-mm-dd"},
      ]);
      expect([9, 10, 11].map(row => {
        const cell = runtime.snapshot().cell(other, {row, col})!;
        return formatCellDisplayValue({input: cell.input, value: cell.value, format: runtime.snapshot().authoredFormat(other, {row, col})});
      })).toEqual(["12%", "23%", "2024-01-02"]);
    }
  } finally {runtime.dispose();}
});

it.each([false, true])("FC1 decimal spill values stay exact with anchor inside selection: %s", async anchorInside => {
  const runtime = await fixture();
  try {
    // D1:D6 = SEQUENCE; only Excel row 3 is filtered out.
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 3, input: "=SEQUENCE(6,1,0.12345,0.11111)"}, {row: 2, col: 0, input: "skip"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {0: {type: "notEquals", value: "skip"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId: id, ranges: [area(0, 3, 5, 3)], format: {displayFormat: "0%"}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(id).filteredRows).toEqual({2: true});
    const token = copy(runtime, area(anchorInside ? 0 : 1, 3, 5, 3)), document = exportWorkbookRangeDocument(token);
    const expected = anchorInside ? [0.12345, 0.23456, 0.45677999999999996, 0.56789, 0.679] : [0.23456, 0.45677999999999996, 0.56789, 0.679];
    expect(document.sheet.cells.map(cell => cell.data.content.kind === "literal" ? cell.data.content.value : cell.data.content)).toEqual(
      expected.map(value => ({kind: "number", value})));
    expect(document.sheet.cells.map(cell => cell.data.content.kind === "literal" ? cell.data.content.input : cell.data.content.formula)).toEqual(
      anchorInside ? ["0.12345", "0.23456", "0.45677999999999996", "0.56789", "0.679"] : ["0.23456", "0.45677999999999996", "0.56789", "0.679"]);
    expect(document.values && [...document.values].sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data)).toEqual(expected.map(value => ({kind: "number", value})));
    expect((await paste(runtime, importWorkbookRangeDocument(JSON.parse(JSON.stringify(document))))).status).toBe("committed");
    expect(runtime.snapshot().cells(other, area(9, 0, anchorInside ? 13 : 12, 0)).map(({cell}) => cell.value)).toEqual(expected.map(value => ({kind: "number", value})));
  } finally {runtime.dispose();}
});

it("FC1 vertical packed seams preserve both visible owners and precedence, dropping hidden owners", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.borders", sheetId: id, writes: [
      {row: 1, col: 0, side: "right", style: {color: "#ff0000"}},
      {row: 1, col: 2, side: "left", style: {color: "#00ff00"}},
      {row: 1, col: 1, side: "right", style: {color: "#0000ff"}},
      {row: 3, col: 1, side: "left", style: {color: "#0000ff"}},
    ]})).status).toBe("committed");
    const token = copy(runtime), document = exportWorkbookRangeDocument(token);
    expect(Object.keys(document.sheet.borderEdges)).toEqual(["v:1:1"]);
    expect(document.sheet.borderEdges["v:1:1"]).toMatchObject({start: {style: {color: "#ff0000"}}, end: {style: {color: "#00ff00"}}});
    expect(document.sheet.borderEdges["v:1:1"].start!.order).toBeLessThan(document.sheet.borderEdges["v:1:1"].end!.order);
    expect((await paste(runtime, importWorkbookRangeDocument(JSON.parse(JSON.stringify(document))))).status).toBe("committed");
    const edges = runtime.snapshot().sheet(other).borderEdges;
    expect(Object.keys(edges)).toEqual(["v:1:9"]);
    expect(edges["v:1:9"]).toMatchObject({start: {style: {color: "#ff0000"}}, end: {style: {color: "#00ff00"}}});
    expect(edges["v:1:9"].start!.order).toBeLessThan(edges["v:1:9"].end!.order);
  } finally {runtime.dispose();}
});
