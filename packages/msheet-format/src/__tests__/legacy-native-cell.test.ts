import {expect, it, vi} from "vitest";
import {cellKey} from "@msheet/core/cell-address";
import {SpreadsheetEngine} from "@msheet/workbook";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {readMsheet, writeMsheet} from "../msheet-adapter";
import {mapLegacyNativeCell} from "../legacy-native-cell";

it("maps serialized legacy literals, formulas and errors into separate authored and cached data", async () => {
  const engine = new SpreadsheetEngine({persistence: null}), sheetId = engine.getState().sheetOrder[0];
  for (const [col, text] of ["42", "Résumé", "TRUE", "=1/0", "=1+2"].entries()) engine.setCellInput(sheetId, 0, col, text);
  const parsed = readMsheet(writeMsheet(engine.createWorkbookDocument()));
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["42", "Résumé", "TRUE", "=1/0", "=1+2"].map((input, col) => ({row: 0, col, input}))});
  const expected = runtime.snapshot().document();
  for (let col = 0; col < 5; col++) {
    const mapped = mapLegacyNativeCell(parsed.sheets[sheetId].cells[cellKey(0, col)]);
    expect(mapped.authored).toEqual(expected.sheets["sheet-1"].cells.find(cell => cell.col === col)!.data);
    expect(mapped.cached.value).toEqual(expected.results.cells["sheet-1"].find(cell => cell.col === col)!.data.value);
  }
});
it("keeps spill results out of authored child content and owns annotations", () => {
  const cell = {input: "", value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 0}}, format: {bold: true}, note: {text: "Keep"}};
  const mapped = mapLegacyNativeCell(cell); cell.format.bold = false; cell.spill.anchor.row = 4;
  expect(mapped.authored).toMatchObject({content: {kind: "literal", input: "", value: null}, format: {bold: true}, note: {text: "Keep"}});
  expect(mapped.cached).toMatchObject({value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 0}}});
});
it("rejects malformed value encodings and does not invoke getters", () => {
  for (const value of [1, {kind: "number", value: Infinity}, {kind: "number", value: 1, extra: true}, {type: "bad"}, {type: "#REF!", message: 3}])
    expect(() => mapLegacyNativeCell({input: "x", value})).toThrow();
  const getter = vi.fn(() => "x");
  expect(() => mapLegacyNativeCell({get input() {return getter();}, value: "x"})).toThrow(); expect(getter).not.toHaveBeenCalled();
});

it("preserves explicit formula-looking text and rejects conflicting spill-child authorship", () => {
  expect(mapLegacyNativeCell({input: "=1+2", value: "=1+2", source: {kind: "text"}}).authored.content)
    .toEqual({kind: "literal", input: "=1+2", value: "=1+2", source: {kind: "text"}});
  expect(() => mapLegacyNativeCell({input: "keep", value: "keep", spill: {kind: "child", anchor: {row: 0, col: 0}}})).toThrow();
});
