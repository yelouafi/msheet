import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {afterEach, expect, it} from "vitest";
import type {CellFormat, CellTextRun} from "@msheet/core/types";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand} from "../index";
import type {CellContent} from "../model/workbook";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const range = (row = 0, col = 0, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const firstBold = [{text: "abc", font: {bold: true}}, {text: "def"}];
const lastBold = [{text: "abc"}, {text: "def", font: {bold: true}}];
const text = (value = "abcdef", runs?: readonly CellTextRun[], input = value): CellContent => ({kind: "literal", input, value, source: {kind: "text"}, ...(runs ? {runs} : {})});
const runtimes: ReturnType<typeof createWorkbookRuntime>[] = [];
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
async function fixture(content = text("abcdef", firstBold), format?: CellFormat, columnFormat?: CellFormat) {
  const seed = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  const {results, ...authored} = document;
  authored.sheets[sheetId].cells = [{row: 0, col: 0, data: {content, ...(format ? {format} : {})}}];
  if (columnFormat) authored.sheets[sheetId].columnFormats = [{start: 0, end: 0, format: columnFormat}];
  const loaded = importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); return loaded.runtime;
}
const cell = (runtime: Awaited<ReturnType<typeof fixture>>, row = 0, col = 0) => runtime.snapshot().cell(sheetId, {row, col});
async function commit(runtime: Awaited<ReturnType<typeof fixture>>, command: SingleWorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result;
}
function specialCommand(runtime: Awaited<ReturnType<typeof fixture>>, mode: "values" | "formula" | "formats", sourceRow = 1) {
  return {kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(sheetId, range(sourceRow))], targetSheetId: sheetId,
    targetRange: range(), options: {mode, operation: "none", transpose: false, skipBlanks: false}} as const;
}
it.each([
  {name: "bold on", runs: lastBold, patch: {bold: true}, expected: undefined},
  {name: "bold off", runs: firstBold, patch: {bold: false}, expected: undefined},
  {name: "size", runs: [{text: "abc"}, {text: "def", font: {fontSize: 20}}], patch: {fontSize: 14}, expected: undefined},
  {name: "italic removes its own override", runs: [{text: "abc"}, {text: "def", font: {italic: false, fontSize: 20}}], patch: {italic: true}, expected: [{text: "abc"}, {text: "def", font: {fontSize: 20}}]},
  {name: "italic keeps size", runs: [{text: "abc"}, {text: "def", font: {fontSize: 20}}], patch: {italic: true}, expected: [{text: "abc"}, {text: "def", font: {fontSize: 20}}]},
  {name: "underline", runs: [{text: "abc", font: {underline: true}}, {text: "def"}], patch: {underline: false}, expected: undefined},
  {name: "strikethrough", runs: [{text: "abc", font: {strikethrough: true}}, {text: "def"}], patch: {strikethrough: false}, expected: undefined},
  {name: "font family", runs: [{text: "abc", font: {fontFamily: "Arial"}}, {text: "def"}], patch: {fontFamily: "Courier"}, expected: undefined},
  {name: "text color", runs: [{text: "abc", font: {textColor: "#ff0000"}}, {text: "def"}], patch: {textColor: "#0000ff"}, expected: undefined},
  {name: "null deletion", runs: firstBold, patch: {bold: null}, expected: undefined},
  {name: "non-font fields", runs: firstBold, patch: {bgColor: "#ffff00", align: "center", displayFormat: "@"}, expected: firstBold},
] as const)("whole-cell $name strips only patched run keys and undo/redo restores exact runs", async ({runs, patch, expected}) => {
  const runtime = await fixture(text("abcdef", runs)), before = runtime.snapshot().document();
  const result = await commit(runtime, {kind: "cells.format", sheetId, writes: [{...point, format: patch}]});
  expect(cell(runtime)?.richText).toEqual(expected);
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});
it.each(["column", "row", "already-bold cell"])("format %s does not skip changed runs without a record format", async mode => {
  const runtime = await fixture(text("abcdef", [{text: "abc", font: {bold: false}}, {text: "def"}]), undefined, mode === "already-bold cell" ? {bold: true} : undefined);
  await commit(runtime, mode === "already-bold cell" ? {kind: "cells.format", sheetId, writes: [{...point, format: {bold: true}}]}
    : {kind: "cells.formatRanges", sheetId, ranges: [range(0, 0, mode === "column" ? 1048575 : 0, mode === "row" ? 16383 : 0)], format: {bold: true}});
  expect(cell(runtime)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}});
  expect(runtime.snapshot().authoredFormat(sheetId, point)).toEqual({bold: true});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([{...point, data: {content: text("abcdef")}}]);
});
it.each([{runs: firstBold, expected: {bold: true}}, {runs: lastBold, expected: undefined}])("new text, number and formula promote the first run only: %j", async ({runs, expected}) => {
  for (const input of ["uvwxyz", "42", '= "formula"', "'1234"]) {
    const runtime = await fixture(text("abcdef", runs));
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{...point, input}]});
    expect(cell(runtime)?.richText).toBeUndefined();
    expect(cell(runtime)?.format).toEqual(expected);
    expect(cell(runtime)?.value).toEqual(input === "42" ? {kind: "number", value: 42} : input === "'1234" ? "1234" : input === "uvwxyz" ? "uvwxyz" : "formula");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  }
});
it("unchanged input retains rich content without promotion", async () => {
  const runtime = await fixture(); const before = runtime.snapshot().document();
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: "abcdef"}]})).status).toBe("unchanged");
  expect(runtime.snapshot().document()).toEqual(before); expect(cell(runtime)?.richText).toEqual(firstBold);
  expect(cell(runtime)?.format).toBeUndefined();
});
it.each([false, true])("shared parse cache stays plain in both write orders: rich first %s", async richFirst => {
  const runtime = await fixture();
  const writes = [{...point, input: "new"}, {row: 1, col: 0, input: "new"}];
  await commit(runtime, {kind: "cells.write", sheetId, writes: richFirst ? writes : [...writes].reverse()});
  expect(cell(runtime)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {bold: true}});
  expect(cell(runtime, 1)).toEqual({input: "new", value: "new", source: {kind: "text"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("promotion settles over the inherited column and cannot promote vertAlign", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc", font: {bold: true, vertAlign: "superscript"}}, {text: "def"}]), undefined, {italic: true});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{...point, input: "new"}]});
  expect(cell(runtime)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {italic: true, bold: true}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([{...point, data: {content: text("new"), format: {italic: true, bold: true}}}]);
});
it.each(["sparse", "table", "editor"])("Clear Contents and empty input promote first run on the %s path", async mode => {
  for (const runs of [firstBold, lastBold]) {
    const runtime = await fixture(text("abcdef", runs));
    if (mode === "table") await commit(runtime, {kind: "table.create", sheetId, name: "Elsewhere", start: {row: 5, col: 2}, end: {row: 7, col: 2}});
    await commit(runtime, mode === "editor" ? {kind: "cells.write", sheetId, writes: [{...point, input: ""}]} : {kind: "cells.clearContent", sheetId, ranges: [range()]});
    expect(cell(runtime)).toEqual(runs === firstBold ? {input: "", value: null, format: {bold: true}} : undefined);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength((mode === "table" ? 1 : 0) + (runs === firstBold ? 1 : 0));
  }
});
it("Clear Contents retains existing metadata plus promotion on the table path", async () => {
  const runtime = await fixture(text("abcdef", firstBold), {italic: true});
  await commit(runtime, {kind: "table.create", sheetId, name: "Elsewhere", start: {row: 5, col: 2}, end: {row: 7, col: 2}});
  await commit(runtime, {kind: "cells.clearContent", sheetId, ranges: [range()]});
  expect(cell(runtime)).toEqual({input: "", value: null, format: {italic: true, bold: true}});
});
it.each(["formatting", "all"] as const)("Clear %s drops runs and cell font", async mode => {
  const runtime = await fixture(text("abcdef", firstBold), {italic: true});
  await commit(runtime, {kind: mode === "all" ? "cells.clearAll" : "cells.clearFormatting", sheetId, ranges: [range()]});
  expect(cell(runtime)).toEqual(mode === "all" ? undefined : {input: "abcdef", value: "abcdef", source: {kind: "text"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(mode === "all" ? 0 : 1);
});
it.each(["values", "formula"] as const)("Paste Special %s from rich source is plain", async mode => {
  const runtime = await fixture();
  await commit(runtime, {kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(), targetSheetId: sheetId, targetStart: {row: 1, col: 0}});
  await commit(runtime, {kind: "cells.clearAll", sheetId, ranges: [range()]});
  await commit(runtime, specialCommand(runtime, mode));
  expect(cell(runtime)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it.each(["abcdef", "new"])("Paste Values onto rich destination keeps unchanged or promotes changed text: %s", async input => {
  const runtime = await fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input}]}); expect((await runtime.execute(specialCommand(runtime, "values"))).status).toBe(input === "abcdef" ? "unchanged" : "committed");
  expect(cell(runtime)).toEqual(input === "abcdef" ? {input, value: input, source: {kind: "text"}, richText: firstBold}
    : {input, value: input, source: {kind: "text"}, format: {bold: true}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("Paste Formats freezes changed effective default font fields only (X8)", async () => {
  const runtime = await fixture(text("uvwxyz", [{text: "uvw"}, {text: "xyz", font: {italic: true}}]));
  await commit(runtime, {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(), targetSheetId: sheetId, targetStart: {row: 0, col: 3}});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 4, format: {bold: true, fontSize: 16, bgColor: "#ffff00"}}]});
  await commit(runtime, {kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(sheetId, range(0, 4))], targetSheetId: sheetId,
    targetRange: range(0, 3), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}});
  expect(cell(runtime, 0, 3)).toEqual({input: "uvwxyz", value: "uvwxyz", source: {kind: "text"}, format: {bold: true, fontSize: 16, bgColor: "#ffff00"},
    richText: [{text: "uvw"}, {text: "xyz", font: {italic: true, bold: false, fontSize: 13}}]});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("Paste Formats freezes inherited italic, defaults and color, with unrepresentable default family following the new family", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc"}, {text: "def", font: {bold: true}}]), undefined, {italic: true});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {italic: false, underline: true, strikethrough: true, fontFamily: "Arial", textColor: "#ff0000"}}]});
  await commit(runtime, specialCommand(runtime, "formats"));
  expect(cell(runtime)?.richText).toEqual([{text: "abc"}, {text: "def", font: {bold: true, italic: true, underline: false, strikethrough: false, textColor: {kind: "theme", slot: "dk1"}}}]);
  expect(cell(runtime)?.format).toEqual({italic: false, underline: true, strikethrough: true, fontFamily: "Arial", textColor: "#ff0000"});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("Paste Formats promotes the source first run before installing the format", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(), targetSheetId: sheetId, targetStart: {row: 1, col: 0}});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{...point, input: "destination"}]});
  await commit(runtime, {kind: "cells.clearFormatting", sheetId, ranges: [range()]});
  await commit(runtime, specialCommand(runtime, "formats"));
  expect(cell(runtime)).toEqual({input: "destination", value: "destination", source: {kind: "text"}, format: {bold: true}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it.each([
  {name: "plain numbers", value: "Item 1", runs: [{text: "Item", font: {bold: true}}, {text: " 1"}], expected: [{text: "Item", font: {bold: true}}, {text: " 2"}], next: "Item 2", step: 1},
  {name: "growing number", value: "Item 9", runs: [{text: "Item "}, {text: "9", font: {bold: true}}], expected: [{text: "Item "}, {text: "10", font: {bold: true}}], next: "Item 10", step: 1},
  {name: "number and suffix", value: "Item 9x", runs: [{text: "Item "}, {text: "9x", font: {bold: true}}], expected: [{text: "Item "}, {text: "10x", font: {bold: true}}], next: "Item 10x", step: 1},
  {name: "first digit font", value: "Item 11", runs: [{text: "Item "}, {text: "1", font: {bold: true}}, {text: "1"}], expected: [{text: "Item "}, {text: "12", font: {bold: true}}], next: "Item 12", step: 1},
  {name: "apostrophe", value: "Item 9", input: "'Item 9", runs: [{text: "Item "}, {text: "9", font: {bold: true}}], expected: [{text: "Item "}, {text: "10", font: {bold: true}}], next: "Item 10", step: 1},
  {name: "negative crossing zero", value: "Item 1", runs: [{text: "Item "}, {text: "1", font: {bold: true}}], expected: [{text: "Item "}, {text: "-1", font: {bold: true}}], next: "Item -1", step: -2},
])("fill series preserves $name by the value number span", async ({value, input, runs, expected, next, step}) => {
  const runtime = await fixture(text(value, runs, input ?? value));
  await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 1), options: {kind: "series", direction: "down", seriesType: "text-number", step}});
  expect(cell(runtime, 1)?.value).toBe(next); expect(cell(runtime, 1)?.richText).toEqual(expected);
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it.each([
  {name: "plain", runs: undefined},
  {name: "rich", runs: [{text: "Item", font: {bold: true}}, {text: " 1"}]},
])("autofill drag copies a single $name Item 1 exactly", async ({runs}) => {
  const runtime = await fixture(text("Item 1", runs));
  await commit(runtime, {kind: "range.autofill", sheetId, source: range(), target: {row: 2, col: 0}});
  expect(cell(runtime, 1)).toEqual({input: "Item 1", value: "Item 1", source: {kind: "text"}, ...(runs ? {richText: runs} : {})});
  expect(cell(runtime, 2)).toEqual({input: "Item 1", value: "Item 1", source: {kind: "text"}, ...(runs ? {richText: runs} : {})});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([
    {...point, data: {content: text("Item 1", runs)}},
    {row: 1, col: 0, data: {content: text("Item 1", runs)}},
    {row: 2, col: 0, data: {content: text("Item 1", runs)}},
  ]);
});
it.each([
  {input: "Lot-1", next: "Lot-2"},
  {input: "ID-001", next: "ID-002"},
  {input: "Order-12", next: "Order-13"},
  {input: "'007", value: "007", next: "'008", nextValue: "'008"},
  {input: "Item 1", next: "Item 2"},
])("plain Fill Series preserves HEAD values for $input", async ({input, value, next, nextValue}) => {
  const runtime = await fixture(text(value ?? input, undefined, input));
  await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 1), options: {kind: "series", direction: "down", seriesType: "text-number", step: 1}});
  expect(cell(runtime, 1)).toEqual({input: next, value: nextValue ?? next, source: {kind: "text"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([
    {...point, data: {content: text(value ?? input, undefined, input)}},
    {row: 1, col: 0, data: {content: text(nextValue ?? next, undefined, next)}},
  ]);
});
it("Fill Series negative step keeps HEAD output with the rewritten span bold", async () => {
  const runtime = await fixture(text("Item 1", [{text: "Item "}, {text: "1", font: {bold: true}}]));
  await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 2), options: {kind: "series", direction: "down", seriesType: "text-number", step: -2}});
  expect(cell(runtime, 1)).toEqual({input: "Item -1", value: "Item -1", source: {kind: "text"}, richText: [{text: "Item "}, {text: "-1", font: {bold: true}}]});
  expect(cell(runtime, 2)).toEqual({input: "Item -3", value: "Item -3", source: {kind: "text"}, richText: [{text: "Item "}, {text: "-3", font: {bold: true}}]});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
});
it("promotion layers every representable first-run font field and drops vertAlign", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc", font: {bold: false, italic: true, underline: true, strikethrough: true, fontFamily: "Arial", fontSize: 20, textColor: "#ff0000", vertAlign: "subscript"}}, {text: "def"}]), {bold: true, bgColor: "#ffff00"});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{...point, input: "new"}]});
  expect(cell(runtime)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {bold: false, italic: true, underline: true, strikethrough: true, fontFamily: "Arial", fontSize: 20, textColor: "#ff0000", bgColor: "#ffff00"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
});
it("an apostrophe-only editor spelling change retains the literal runs", async () => {
  const runtime = await fixture(text("abcdef", firstBold, "'abcdef"));
  expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [{...point, input: "abcdef"}]})).status).toBe("unchanged");
  expect(cell(runtime)).toEqual({input: "'abcdef", value: "abcdef", source: {kind: "text"}, richText: firstBold});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
});
it("explicit numeric text keeps its number run after series rewriting", async () => {
  const runtime = await fixture(text("9", [{text: "9", font: {bold: true}}], "'9"));
  await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 1), options: {kind: "series", direction: "down", seriesType: "text-number", step: 1}});
  expect(cell(runtime, 1)).toEqual({input: "'10", value: "10", source: {kind: "text"}, richText: [{text: "10", font: {bold: true}}]});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("text-formatted numeric seed keeps its rich run in Fill Series", async () => {
  const runtime = await fixture(text("9", [{text: "9", font: {bold: true}}]), {displayFormat: "@"});
  await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 1), options: {kind: "series", direction: "down", seriesType: "text-number", step: 1}});
  expect(cell(runtime, 1)).toEqual({input: "10", value: "10", source: {kind: "text"}, format: {displayFormat: "@"}, richText: [{text: "10", font: {bold: true}}]});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("series blank lanes freeze a rich destination's effective old font", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc"}, {text: "def", font: {italic: true}}]));
  await commit(runtime, {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(), targetSheetId: sheetId, targetStart: {row: 1, col: 0}});
  await commit(runtime, {kind: "cells.formatRanges", sheetId, ranges: [range(0, 0, 0, 16383)], format: {bold: true, fontSize: 16}});
  await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 1), options: {kind: "series", direction: "down", seriesType: "number", step: 1}});
  expect(cell(runtime, 1)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, format: {bold: true, fontSize: 16},
    richText: [{text: "abc"}, {text: "def", font: {italic: true, bold: false, fontSize: 13}}]});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
});
it("header normalization promotes rich text over inherited font when a duplicate label changes", async () => {
  const runtime = await fixture(text("abcdef", firstBold), undefined, {italic: true});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "abcdef"}]});
  await commit(runtime, {kind: "table.create", sheetId, name: "Rich", start: point, end: {row: 2, col: 1}});
  // The second duplicate changes; put the rich cell there instead, then trigger normalization.
  await commit(runtime, {kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(), targetSheetId: sheetId, targetStart: {row: 0, col: 1}});
  expect(cell(runtime, 0, 1)).toEqual({input: "abcdef2", value: "abcdef2", source: {kind: "text"}, format: {italic: true, bold: true}});
  expect(runtime.snapshot().document().tables["table-1"].columns.map(column => column.name)).toEqual(["abcdef", "abcdef2"]);
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("Paste Formats freezes an old authored family but leaves hyperlink color inherited", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc"}, {text: "def", font: {italic: true}}]), {fontFamily: "Arial"});
  await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{...point, hyperlink: {kind: "external", target: "https://example.test"}}]});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {fontFamily: "Courier", textColor: "#ff0000"}}]});
  await commit(runtime, specialCommand(runtime, "formats"));
  expect(cell(runtime)?.richText).toEqual([{text: "abc"}, {text: "def", font: {italic: true, fontFamily: "Arial"}}]);
  expect(cell(runtime)?.format).toEqual({fontFamily: "Courier", textColor: "#ff0000"});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("Paste Formats promotes source text color before copyDefaultText", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc", font: {bold: true, textColor: "#123456"}}, {text: "def"}]));
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "destination"}]});
  await commit(runtime, {...specialCommand(runtime, "formats", 0), targetRange: range(1)});
  expect(cell(runtime, 1)).toEqual({input: "destination", value: "destination", source: {kind: "text"}, format: {bold: true, textColor: "#123456"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it.each(["sparse", "table", "editor"])("emptying an inherited rich cell settles identically on the %s path", async mode => {
  for (const runs of [firstBold, lastBold]) {
    const runtime = await fixture(text("abcdef", runs), undefined, {italic: true});
    if (mode === "table") await commit(runtime, {kind: "table.create", sheetId, name: "Elsewhere", start: {row: 5, col: 2}, end: {row: 7, col: 2}});
    await commit(runtime, mode === "editor" ? {kind: "cells.write", sheetId, writes: [{...point, input: ""}]} : {kind: "cells.clearContent", sheetId, ranges: [range()]});
    expect(cell(runtime)).toEqual(runs === firstBold ? {input: "", value: null, format: {italic: true, bold: true}} : undefined);
    expect(runtime.snapshot().authoredFormat(sheetId, point)).toEqual(runs === firstBold ? {italic: true, bold: true} : {italic: true});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength((mode === "table" ? 1 : 0) + (runs === firstBold ? 1 : 0));
  }
});
it("converting a table to a range keeps run overrides above the permanent table font", async () => {
  const runs = [{text: "abc", font: {bold: false}}, {text: "def"}];
  const runtime = await fixture(text("abcdef", runs));
  await commit(runtime, {kind: "table.create", sheetId, name: "Rich", start: point, end: {row: 2, col: 0}});
  await commit(runtime, {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
  expect(cell(runtime)?.richText).toEqual(runs);
  expect(cell(runtime)?.format?.bold).toBe(true);
  expect(Object.values(runtime.snapshot().document().tables)).toHaveLength(0);
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  expect(runtime.snapshot().document().sheets[sheetId].cells.map(cell => cell.row)).toEqual([0, 1]);
});

it("Clear Formats removes a superscript-only run", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc", font: {vertAlign: "superscript"}}, {text: "def"}]));
  await commit(runtime, {kind: "cells.clearFormatting", sheetId, ranges: [range()]});
  expect(cell(runtime)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([{...point, data: {content: text()}}]);
});
it.each([false, true])("unchanged rich editMany input isolates its shared cache: rich first %s", async richFirst => {
  const runtime = await fixture();
  const writes = [{...point, input: "abcdef"}, {row: 1, col: 0, input: "abcdef"}];
  await commit(runtime, {kind: "cells.editMany", sheetId, writes: richFirst ? writes : [...writes].reverse()});
  expect(cell(runtime)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, richText: firstBold});
  expect(cell(runtime, 1)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it.each(["finite", "whole-column"])("Paste Values settles promotion over protected destination axes: %s", async mode => {
  const runtime = await fixture(text("abcdef", firstBold), undefined, {italic: true, locked: false});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "new"}]});
  const source = runtime.snapshot().captureRange(sheetId, range(0, 1, mode === "finite" ? 0 : 1048575));
  await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  await commit(runtime, {kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(),
    options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}});
  expect(cell(runtime)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {italic: true, locked: false, bold: true}});
  expect(runtime.snapshot().authoredFormat(sheetId, point)).toEqual({italic: true, locked: false, bold: true});
  await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{...point, input: "next"}]});
  expect(cell(runtime)).toEqual({input: "next", value: "next", source: {kind: "text"}, format: {italic: true, locked: false, bold: true}});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
});
it("whole-column Paste Formats freezes runs against the old effective axis", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc"}, {text: "def", font: {italic: true}}]), undefined, {fontSize: 18});
  await commit(runtime, {kind: "cells.formatRanges", sheetId, ranges: [range(0, 1, 1048575)], format: {fontSize: 16, bold: true}});
  const before = runtime.snapshot().document();
  const result = await commit(runtime, {kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(sheetId, range(0, 1, 1048575))], targetSheetId: sheetId, targetRange: range(),
    options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}});
  expect(runtime.snapshot().authoredFormat(sheetId, point)).toEqual({fontSize: 16, bold: true});
  expect(cell(runtime)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, richText: [{text: "abc"}, {text: "def", font: {italic: true, bold: false, fontSize: 18}}]});
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  const after = runtime.snapshot().document(), loaded = loadWorkbookRuntime(after, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});
it("column resize promotes a normalized duplicate rich header with exact undo/redo", async () => {
  const runtime = await fixture(text("abcdef", [{text: "abc", font: {italic: true}}, {text: "def"}]));
  await commit(runtime, {kind: "range.copy", sourceSheetId: sheetId, sourceRange: range(), targetSheetId: sheetId, targetStart: {row: 0, col: 1}});
  await commit(runtime, {kind: "table.create", sheetId, name: "Rich", start: point, end: {row: 2, col: 0}});
  const before = runtime.snapshot().document();
  const result = await commit(runtime, {kind: "table.resizeColumns", tableId: "table-1", columns: 2, totalsContentPolicy: "reject"});
  expect(cell(runtime, 0, 1)).toEqual({input: "abcdef2", value: "abcdef2", source: {kind: "text"}, format: {italic: true}});
  expect(runtime.snapshot().document().tables["table-1"].columns.map(column => column.name)).toEqual(["abcdef", "abcdef2"]);
  expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});
