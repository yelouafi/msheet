import {expect, it} from "vitest";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand} from "../index";
import {readCandidateCell} from "../features/candidate-cell";
import {CellEditor} from "../internal/cell-store";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import type {GeneratedCell} from "../model/generated-sheet";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

const sheetId = "sheet-1", runs = [{text: "abc", font: {bold: true}}, {text: "def"}];
const rich = {kind: "literal" as const, input: "abcdef", value: "abcdef", source: {kind: "text" as const}, runs};
const range = (row: number, col = 0, endRow = row) => ({start: {row, col}, end: {row: endRow, col}});
async function fixture(content = rich) {
  const seed = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await seed.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "abcdef"}, {row: 1, col: 0, input: "aardvark"}]});
  const {results, ...authored} = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  authored.sheets[sheetId].cells.find((cell: {row: number}) => cell.row === 0).data.content = content;
  const loaded = importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
it.each([
  {name: "copy/paste", command: {kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 4, col: 0}}, row: 4},
  {name: "move", command: {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 4, col: 0}}, row: 4},
  {name: "autofill copy", command: {kind: "range.autofill", sheetId, source: range(0), target: {row: 3, col: 0}}, row: 3},
  {name: "sort", command: {kind: "range.sort", sheetId, range: range(0, 0, 1), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]}, row: 1},
  {name: "insert shift", command: {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0)}, row: 1},
  {name: "sheet copy", command: {kind: "sheet.duplicate", sheetId, beforeSheetId: null}, row: 0, targetSheet: "sheet-2"},
] satisfies {name: string; command: SingleWorkbookCommand; row: number; targetSheet?: string}[])("$name carries runs with undo/redo and strict export-load equality", async ({command, row, ...test}) => {
  const runtime = await fixture(), before = runtime.snapshot().document();
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
  expect(runtime.snapshot().cell("targetSheet" in test ? test.targetSheet! : sheetId, {row, col: 0})?.richText).toEqual(runs);
  const after = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(after, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  runtime.dispose();
});
it("delete shift carries runs after insertion, with differential equality after edit and undo", async () => {
  const runtime = await fixture();
  for (const command of [
    {kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "edited"}]},
    {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0)},
    {kind: "range.shiftCells", sheetId, axis: "row", operation: "delete", range: range(0)},
  ] satisfies SingleWorkbookCommand[]) {
    const before = runtime.snapshot().document(), result = await runtime.execute(command);
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot().document(), loaded = loadWorkbookRuntime(after, {resultAgreement: "strict"}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();
    await runtime.restore(result.commit.history, "undo");
    const undone = loadWorkbookRuntime(runtime.snapshot().document(), {resultAgreement: "strict"}, () => {});
    expect(undone.status).toBe("loaded"); if (undone.status !== "loaded") throw Error(undone.message);
    expect(undone.runtime.snapshot().document()).toEqual(before); undone.runtime.dispose();
    await runtime.restore(result.commit.history, "redo");
  }
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.richText).toEqual(runs);
  runtime.dispose();
});
it("Clear Contents and changed text remove runs and promote first-run font", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 4, col: 0}});
  expect((await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [range(0)]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual({input: "", value: null, format: {bold: true}});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 0, input: "uvwxyz"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})).toEqual({input: "uvwxyz", value: "uvwxyz", source: {kind: "text"}, format: {bold: true}});
  const authored = runtime.snapshot().document().sheets[sheetId].cells;
  expect(authored).toHaveLength(3);
  expect(authored.find(cell => cell.row === 4)?.data).toEqual({content: {kind: "literal", input: "uvwxyz", value: "uvwxyz", source: {kind: "text"}}, format: {bold: true}});
  runtime.dispose();
});
it("a formula referencing rich text yields a plain value", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toEqual({input: "=A1", value: "abcdef", source: {kind: "formula"}});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.richText).toEqual(runs); runtime.dispose();
});
it("generated, region-blank and calculated spill layers mask authored rich text", () => {
  const cells = new CellEditor<AuthoredCell>(null); cells.set(0, 0, {content: rich});
  const generated = new CellEditor<GeneratedCell>(null); generated.set(0, 0, {pivotId: "p", value: "generated"});
  const calculated = new CellEditor<CalculatedCell>(null); calculated.set(0, 0, {value: "spill", spill: {kind: "child", anchor: {row: 2, col: 0}}});
  const layers = {cells: cells.finish().cells, calculated: null};
  const budget = () => createCalculationBudget(resolveCalculationLimits());
  expect(readCandidateCell(layers, 0, 0, budget())?.richText).toEqual(runs);
  expect(readCandidateCell({...layers, generated: {cells: generated.finish().cells, regions: []}}, 0, 0, budget())).toEqual({input: "", value: "generated"});
  expect(readCandidateCell({...layers, generated: {cells: null, regions: [{sheetId, anchor: {row: 0, col: 0}, range: range(0), width: 1, height: 1}]}}, 0, 0, budget())).toEqual({input: "", value: null});
  expect(readCandidateCell({...layers, calculated: calculated.finish().cells}, 0, 0, budget())).toEqual({input: "abcdef", value: "spill", source: {kind: "formula"}, spill: {kind: "child", anchor: {row: 2, col: 0}}});
});
it("table header text equality retains rich presentation on creation and another header edit", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "table.create", sheetId, name: "Rich", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Other"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.richText).toEqual(runs);
  expect(runtime.snapshot().document().tables["table-1"].columns.map(column => column.name)).toEqual(["abcdef", "Other"]);
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.richText).toEqual(runs);
  loaded.runtime.dispose(); runtime.dispose();
});
it("newly admitted table header with the same text keeps runs on column resize", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 0, col: 1}});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "First"}]});
  await runtime.execute({kind: "table.create", sheetId, name: "Rich", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  expect((await runtime.execute({kind: "table.resizeColumns", tableId: "table-1", columns: 2, totalsContentPolicy: "reject"})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.richText).toEqual(runs);
  runtime.dispose();
});
it("rich Total overrides carry runs through total rematerialization and load", async () => {
  const seed = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await seed.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await seed.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  const total = document.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 3 && cell.col === 0);
  total.data.content.runs = [{text: "To", font: {italic: true}}, {text: "tal"}];
  document.tables["table-1"].columns[0].totalOverride = total.data.content;
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: false})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.richText).toEqual([{text: "To", font: {italic: true}}, {text: "tal"}]);
  expect(runtime.snapshot().document().tables["table-1"].columns).toHaveLength(2);
  runtime.dispose();
});

it("explicit-text read model keeps value and runs while a reference yields plain text", async () => {
  const runtime = await fixture({kind: "literal", input: "'1234", value: "1234", source: {kind: "text"},
    runs: [{text: "12", font: {bold: true}}, {text: "34"}]});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual({input: "'1234", value: "1234", source: {kind: "text"},
    richText: [{text: "12", font: {bold: true}}, {text: "34"}]});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toEqual({input: "=A1", value: "1234", source: {kind: "formula"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  runtime.dispose();
});
it('formula overwrite removes runs, strictly reloads and undo restores rich content', async () => {
  const runtime = await fixture();
  const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '="plain"'}]});
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
  const document = runtime.snapshot().document();
  expect(document.sheets[sheetId].cells).toHaveLength(2);
  expect(document.sheets[sheetId].cells.find(cell => cell.row === 0)?.data).toEqual({content: {kind: "formula", formula: '="plain"'}, format: {bold: true}});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual({input: '="plain"', value: "plain", source: {kind: "formula"}, format: {bold: true}});
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, richText: runs});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 0)?.data).toEqual({content: rich});
  runtime.dispose();
});
it("pasting bold Total replaces italic override through hide, show and strict reload", async () => {
  const seed = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await seed.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 0, input: "Total"}]});
  await seed.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await seed.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  const italic = [{text: "To", font: {italic: true}}, {text: "tal"}];
  document.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 3 && cell.col === 0).data.content.runs = italic;
  document.tables["table-1"].columns[0].totalOverride = {kind: "literal", input: "Total", value: "Total", source: {kind: "text"}, runs: italic};
  document.sheets[sheetId].cells.find((cell: {row: number}) => cell.row === 8).data.content.runs = [{text: "To", font: {bold: true}}, {text: "tal"}];
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(8), targetSheetId: sheetId, targetStart: {row: 3, col: 0}})).status).toBe("committed");
  const assertBold = (view: ReturnType<typeof runtime.snapshot>) => {
    expect(view.cell(sheetId, {row: 3, col: 0})).toEqual({input: "Total", value: "Total", source: {kind: "text"},
      richText: [{text: "To", font: {bold: true}}, {text: "tal"}]});
    expect(view.document().tables["table-1"].columns).toHaveLength(2);
    expect(view.document().tables["table-1"].columns[0].totalOverride).toEqual({kind: "literal", input: "Total", value: "Total", source: {kind: "text"},
      runs: [{text: "To", font: {bold: true}}, {text: "tal"}]});
  };
  assertBold(runtime.snapshot());
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: false})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  assertBold(runtime.snapshot());
  const reloaded = loadWorkbookRuntime(runtime.snapshot().document(), {resultAgreement: "strict"}, () => {});
  expect(reloaded.status).toBe("loaded"); if (reloaded.status !== "loaded") throw Error(reloaded.message);
  assertBold(reloaded.runtime.snapshot()); reloaded.runtime.dispose(); runtime.dispose();
});

it.each(["creation", "column resize"])("explicit rich header uses value on table %s and strictly loads", async mode => {
  const runtime = await fixture({kind: "literal", input: "'1234", value: "1234", source: {kind: "text"},
    runs: [{text: "12", font: {bold: true}}, {text: "34"}]});
  if (mode === "column resize") {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "First"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 0, col: 2}})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Rich", start: {row: 0, col: 1}, end: {row: 2, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.resizeColumns", tableId: "table-1", columns: 2, totalsContentPolicy: "reject"})).status).toBe("committed");
  } else expect((await runtime.execute({kind: "table.create", sheetId, name: "Rich", start: {row: 0, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
  const col = mode === "creation" ? 0 : 2;
  expect(runtime.snapshot().cell(sheetId, {row: 0, col})).toEqual({input: "'1234", value: "1234", source: {kind: "text"},
    richText: [{text: "12", font: {bold: true}}, {text: "34"}]});
  expect(runtime.snapshot().document().tables["table-1"].columns.map(column => column.name)).toEqual(mode === "creation" ? ["1234"] : ["First", "1234"]);
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col})).toEqual({input: "'1234", value: "1234", source: {kind: "text"},
    richText: [{text: "12", font: {bold: true}}, {text: "34"}]});
  loaded.runtime.dispose(); runtime.dispose();
});

it("command semantics strictly export-load after format, replace, clear formats, paste values and paste formats", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 4, col: 0}});
  await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(0), targetSheetId: sheetId, targetStart: {row: 5, col: 0}});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 5, col: 0, format: {italic: true}}]});
  const source = runtime.snapshot().captureRange(sheetId, range(0));
  for (const command of [
    {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {italic: true}}]},
    {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "abcdXYf"}]},
    {kind: "cells.clearFormatting", sheetId, ranges: [range(4)]},
    {kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(0), options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}},
    {kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(5), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}},
  ] satisfies SingleWorkbookCommand[]) {
    const before = runtime.snapshot().document(), result = await runtime.execute(command);
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const expectedContent = command.kind === "cells.clearFormatting" ? {kind: "literal", input: "abcdef", value: "abcdef", source: {kind: "text"}}
      : command.kind === "range.pasteSpecial" && command.options.mode === "formats" ? {kind: "literal", input: "abcdef", value: "abcdef", source: {kind: "text"}, runs: [{text: "abc", font: {bold: true, italic: true}}, {text: "def"}]} : undefined;
    const targetRow = command.kind === "cells.clearFormatting" ? 4 : 5;
    const assertContent = (view: ReturnType<typeof runtime.snapshot>) => {
      expect(view.document().sheets[sheetId].cells).toHaveLength(4);
      if (expectedContent) expect(view.document().sheets[sheetId].cells.find(cell => cell.row === targetRow)?.data.content).toEqual(expectedContent);
    };
    assertContent(runtime.snapshot());
    const after = runtime.snapshot().document(), loaded = loadWorkbookRuntime(after, {resultAgreement: "strict"}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(after); assertContent(loaded.runtime.snapshot()); loaded.runtime.dispose();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); assertContent(runtime.snapshot());
  }
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(4);
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, format: {bold: true, italic: true}});
  runtime.dispose();
});

it.each(["format", "clear formats", "paste formats", "edit", "replace", "fill copy", "fill series", "autofill"])("rich total override follows %s through strict reload and hide/show", async mode => {
  const seed = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await seed.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await seed.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  await seed.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "Item 9"}, {row: 8, col: 0, input: "source"}]});
  await seed.execute({kind: "cells.format", sheetId, writes: [{row: 8, col: 0, format: {bold: true, fontSize: 16}}]});
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  const totalContent = {kind: "literal", input: "Total", value: "Total", source: {kind: "text"}, runs: [{text: "To", font: {italic: true}}, {text: "tal"}]};
  document.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 3 && cell.col === 0).data.content = totalContent;
  document.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 2 && cell.col === 0).data.content.runs = [{text: "Item "}, {text: "9", font: {bold: true}}];
  document.tables["table-1"].columns[0].totalOverride = totalContent;
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot().document();
  const command: SingleWorkbookCommand = mode === "format" ? {kind: "cells.format", sheetId, writes: [{row: 3, col: 0, format: {italic: true}}]}
    : mode === "clear formats" ? {kind: "cells.clearFormatting", sheetId, ranges: [range(3)]}
    : mode === "paste formats" ? {kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(sheetId, range(8))], targetSheetId: sheetId, targetRange: range(3), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}}
    : mode === "edit" ? {kind: "cells.edit", sheetId, row: 3, col: 0, input: "new"}
    : mode === "replace" ? {kind: "cells.editMany", sheetId, writes: [{row: 3, col: 0, input: "ToXYl"}]}
    : mode === "autofill" ? {kind: "range.autofill", sheetId, source: range(2), target: {row: 3, col: 0}}
    : {kind: "range.fill", sheetId, range: range(2, 0, 3), options: mode === "fill copy" ? {kind: "copy", direction: "down"} : {kind: "series", direction: "down", seriesType: "text-number", step: 1}};
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
  const expected = mode === "paste formats" ? {kind: "literal", input: "Total", value: "Total", source: {kind: "text"}, runs: [{text: "To", font: {italic: true, bold: false, fontSize: 13}}, {text: "tal"}]}
    : mode === "format" || mode === "clear formats" ? {kind: "literal", input: "Total", value: "Total", source: {kind: "text"}}
    : mode === "edit" || mode === "replace" ? {kind: "literal", input: mode === "edit" ? "new" : "ToXYl", value: mode === "edit" ? "new" : "ToXYl", source: {kind: "text"}}
    : mode === "fill copy" || mode === "autofill" ? {kind: "literal", input: "Item 9", value: "Item 9", source: {kind: "text"}, runs: [{text: "Item "}, {text: "9", font: {bold: true}}]}
    : {kind: "literal", input: "Item 10", value: "Item 10", source: {kind: "text"}, runs: [{text: "Item "}, {text: "10", font: {bold: true}}]};
  const assertTotal = (view: ReturnType<typeof runtime.snapshot>) => {
    expect(view.document().tables["table-1"].columns).toHaveLength(2);
    expect(view.document().tables["table-1"].columns[0].totalOverride).toEqual(expected);
    expect(view.document().sheets[sheetId].cells).toHaveLength(5);
    expect(view.document().sheets[sheetId].cells.find(cell => cell.row === 3 && cell.col === 0)?.data.content).toEqual(expected);
  };
  assertTotal(runtime.snapshot());
  const after = runtime.snapshot().document(), strict = loadWorkbookRuntime(after, {resultAgreement: "strict"}, () => {});
  expect(strict.status).toBe("loaded"); if (strict.status !== "loaded") throw Error(strict.message);
  assertTotal(strict.runtime.snapshot()); strict.runtime.dispose();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); assertTotal(runtime.snapshot());
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: false})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  assertTotal(runtime.snapshot()); runtime.dispose();
});
