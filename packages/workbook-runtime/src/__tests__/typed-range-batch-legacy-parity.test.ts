import {expect, it} from "vitest";
import {createWorkbookRuntime, createWorkbookRangeDocumentImportTask, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("stages typed batch values without publishing workbook state before paste", async () => {
  const runtime = createWorkbookRuntime({rows: 1, cols: 1}, () => {});
  try {
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    const task = createWorkbookRangeDocumentImportTask({range: {start: {row: 0, col: 0}, end: {row: 0, col: 3}},
      sheet: {id: sheetId, name: "Sheet1", gridRows: 1, gridCols: 4, borderEdges: {}, cells: [
        {row: 0, col: 0, data: {content: {kind: "literal", input: "Alpha", value: "Alpha", source: {kind: "text"}}}},
        {row: 0, col: 1, data: {content: {kind: "literal", input: "0.25", value: {kind: "number", value: 0.25}, source: {kind: "number", fractionDigits: 2, isPercent: false}}}},
        {row: 0, col: 2, data: {content: {kind: "literal", input: "TRUE", value: true, source: {kind: "boolean"}}}},
        {row: 0, col: 3, data: {content: {kind: "formula", formula: "=B1*4"}}},
      ]}});
    expect(task.prepareNext(2)).toBe(false);
    expect(runtime.snapshot()).toBe(before);
    expect(task.prepareNext(2)).toBe(true);
    const source = task.finish();
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    const result = await runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 0, col: 0}});
    expect(result.status).toBe("committed");
    expect(publications).toBe(1);
    expect([0, 1, 2, 3].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual(["Alpha", {kind: "number", value: 0.25}, true, {kind: "number", value: 1}]);
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 1, columns: 4});
    if (result.status !== "committed") throw Error("Expected paste commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}}
  } finally {runtime.dispose();}
});

it("owns typed range metadata independently of caller mutations before paste", async () => {
  const runtime = createWorkbookRuntime({rows: 1, cols: 1}, () => {});
  try {
    const input = {range: {start: {row: 2, col: 1}, end: {row: 3, col: 2}}, sheet: {
      id: sheetId, name: "Sheet1", gridRows: 4, gridCols: 3, borderEdges: {}, cells: [
        {row: 2, col: 1, data: {content: {kind: "literal", input: "Alpha", value: "Alpha", source: {kind: "text"}}}},
        {row: 2, col: 2, data: {content: {kind: "literal", input: "TRUE", value: true, source: {kind: "boolean"}}}},
        {row: 3, col: 1, data: {content: {kind: "literal", input: "0.25", value: {kind: "number", value: 0.25}, source: {kind: "number", fractionDigits: 2, isPercent: true}}, format: {bold: true}}},
        {row: 3, col: 2, data: {content: {kind: "literal", input: "12:00", value: {kind: "number", value: 0.5}, source: {kind: "temporal", temporalKind: "time"}}, format: {italic: true}}},
      ],
    }};
    const before = runtime.snapshot();
    const task = createWorkbookRangeDocumentImportTask(input);
    expect(task.prepareNext(2)).toBe(false);
    expect(runtime.snapshot()).toBe(before);
    input.range.start.row = 6; input.range.start.col = 6;
    input.sheet.gridRows = 99;
    for (const cell of input.sheet.cells) {
      cell.row = 6; cell.col = 6; cell.data.content.input = "hostile"; cell.data.content.value = "hostile";
      cell.data.content.source.kind = "text";
      Object.assign(cell.data.content.source, {fractionDigits: 0, isPercent: false, temporalKind: "date"});
      if (cell.data.format) {cell.data.format.bold = false; cell.data.format.italic = false;}
    }
    input.sheet.cells.length = 0;
    expect(task.prepareNext(1)).toBe(false);
    const source = task.finish();
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 2, col: 1}})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "Alpha", value: "Alpha"});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})).toMatchObject({input: "TRUE", value: true});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})).toMatchObject({input: "0.25", value: {kind: "number", value: 0.25}, source: {kind: "number", fractionDigits: 2, isPercent: true}, format: {bold: true}});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})).toMatchObject({input: "12:00", value: {kind: "number", value: 0.5}, source: {kind: "temporal", temporalKind: "time"}, format: {italic: true}});
    expect(runtime.snapshot().document().sheets[sheetId].cells.some(cell => cell.row === 6 && cell.col === 6)).toBe(false);
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 4, columns: 3});
  } finally {runtime.dispose();}
});
