import type {AuthoredCell} from "../model/workbook";
import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readStoredCell} from "../internal/cell-store";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const sheetId = "sheet-1";
const read = (runtime: WorkbookRuntime, row: number, col: number) => {
  const stored = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells, row, col);
  return stored.present ? stored.value : undefined;
};
it.each([
  {axis: "row", start: 4, end: 5, target: 8, expected: [9, 11, 13], positions: [6, 7, 8]},
  {axis: "row", start: 4, end: 5, target: 1, expected: [-1, 1, 3], positions: [1, 2, 3]},
  {axis: "col", start: 4, end: 5, target: 8, expected: [9, 11, 13], positions: [6, 7, 8]},
  {axis: "col", start: 4, end: 5, target: 1, expected: [-1, 1, 3], positions: [1, 2, 3]},
] as const)("extends an arithmetic block toward $axis $target with exact history", async ({axis, start, end, target, expected, positions}) => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  const coord = (index: number) => axis === "row" ? {row: index, col: 2} : {row: 2, col: index};
  await runtime.execute({kind: "cells.write", sheetId, writes: [{...coord(start), input: "5"}, {...coord(end), input: "7"}]});
  const before = runtime.read().state;
  const result = await runtime.execute({kind: "range.autofill", sheetId, source: {start: coord(start), end: coord(end)}, target: coord(target)});
  expect(result.status).toBe("committed");
  expect(positions.map(index => {const cell = coord(index); return read(runtime, cell.row, cell.col)?.content;})).toEqual(expected.map(value => ({kind: "literal", input: String(value), value: {kind: "number", value}, source: {kind: "number", fractionDigits: 0, isPercent: false}})));
  const after = runtime.read().state;
  if (result.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});
it("repeats formula and blank lanes, shifting each formula from its actual donor", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "=A3+1"}, {row: 3, col: 1, input: "=A4+10"}, {row: 3, col: 2, input: "Label"}, {row: 4, col: 2, input: "Erase"}]});
  expect((await runtime.execute({kind: "range.autofill", sheetId, source: {start: {row: 2, col: 1}, end: {row: 3, col: 2}}, target: {row: 6, col: 2}})).status).toBe("committed");
  expect([4, 5, 6].map(row => read(runtime, row, 1)?.content)).toEqual(["=A5+1", "=A6+10", "=A7+1"].map(formula => ({kind: "formula", formula})));
  expect(read(runtime, 4, 2)).toBeUndefined(); expect(read(runtime, 5, 2)?.content).toMatchObject({input: "Label"}); expect(read(runtime, 6, 2)).toBeUndefined();
});
it("repeats donor formats, hyperlinks and borders while preserving rule populations", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Red"}, {row: 1, col: 0, input: "Blue"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bgColor: "#ff0000"}}, {row: 1, col: 0, format: {bgColor: "#0000ff"}}]});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.com"}}]});
  await runtime.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}, {row: 1, col: 0, side: "right", style: {color: "#0000ff"}}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}}});
  expect((await runtime.execute({kind: "range.autofill", sheetId, source: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, target: {row: 5, col: 0}})).status).toBe("committed");
  expect([2, 3, 4, 5].map(row => read(runtime, row, 0)?.format?.bgColor)).toEqual(["#ff0000", "#0000ff", "#ff0000", "#0000ff"]);
  expect(read(runtime, 2, 0)?.hyperlink).toMatchObject({target: "https://example.com"});
  expect(read(runtime, 3, 0)?.hyperlink).toBeUndefined();
  const sheet = runtime.read().state.document.sheets[sheetId];
  expect(sheet.borderEdges["v:1:2"].start?.style.color).toBe("#ff0000"); expect(sheet.borderEdges["v:1:3"].start?.style.color).toBe("#0000ff");
  expect(sheet.conditionalFormats).toHaveLength(2); expect(sheet.conditionalFormats![1].ranges).toEqual([{start: {row: 2, col: 0}, end: {row: 5, col: 0}}]);
});
it("rejects merged, protected, invalid and validation-failing destinations atomically", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {}), source = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "bad"}]});
  const fill = {kind: "range.autofill" as const, sheetId, source, target: {row: 2, col: 0}};
  const before = runtime.read();
  expect((await runtime.execute({kind: "workbook.batch", commands: [fill, {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}}]})).status).toBe("rejected");
  expect(runtime.read()).toBe(before);
  expect((await runtime.execute({...fill, target: {row: 20, col: 0}})).status).toBe("rejected"); expect(runtime.read()).toBe(before);
  await runtime.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}, mode: "all", coveredContent: "reject"});
  const merged = runtime.read(); expect((await runtime.execute(fill)).status).toBe("rejected"); expect(runtime.read()).toBe(merged);
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  const protectedVersion = runtime.read(); expect((await runtime.execute({...fill, target: {row: 1, col: 0}})).status).toBe("rejected"); expect(runtime.read()).toBe(protectedVersion);
});
it("retains destination annotations for inferred series and extends localized dates", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2026-03-01"}, {row: 1, col: 0, input: "2026-03-03"}]});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, note: {author: "Author", text: "Source note"}}, {row: 2, col: 0, note: {author: "Author", text: "Keep destination"}}]});
  const result = await runtime.execute({kind: "range.autofill", sheetId, source: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, target: {row: 3, col: 0}});
  expect(result.status).toBe("committed");
  expect(read(runtime, 2, 0)?.note).toEqual({author: "Author", text: "Keep destination"}); expect(read(runtime, 3, 0)?.note).toBeUndefined();
  const first = read(runtime, 0, 0)!.content;
  if (first.kind !== "literal" || !first.value || typeof first.value !== "object" || first.value.kind !== "number") throw new Error("Expected a date seed.");
  expect(read(runtime, 2, 0)?.content).toMatchObject({value: {kind: "number", value: first.value.value + 4}, source: {kind: "temporal", temporalKind: "date"}});
});
