import {expect, it} from "vitest";
import {createEmptyWorkbook} from "../model/create-workbook";
import {prepareCellInputs} from "../features/cell-input";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
const settings = createEmptyWorkbook().document.settings;

it("clears exact empty content-only inputs while preserving net edits and required dimensions", () => {
  const before = prepareCellInputs(null, [
    {row: 0, col: 0, input: "original"}, {row: 1, col: 0, input: "=1+2"},
  ], settings);
  const result = prepareCellInputs(before.cells, [
    {row: 0, col: 0, input: "replacement"}, {row: 0, col: 0, input: "", interpretation: "text"},
    {row: 1, col: 0, input: "", formulaMode: "canonical"},
    {row: 2, col: 0, input: "temporary"}, {row: 2, col: 0, input: ""},
    {row: 100, col: 30, input: ""},
  ], settings);
  expect(result.cells).toBeNull();
  expect(result.changes).toEqual(before.changes.map(change => ({...change, before: change.after, after: {present: false}})));
  expect(result.requiredRows).toBe(101); expect(result.requiredCols).toBe(31);
  expect(readStoredCell(before.cells, 0, 0)).toMatchObject({present: true, value: {content: {input: "original"}}});
  expect(() => prepareCellInputs(null, [{row: 0, col: 0, input: "", interpretation: "invalid" as never}], settings)).toThrow("valid coordinates");
  expect(() => prepareCellInputs(null, [{row: -1, col: 0, input: ""}], settings)).toThrow("valid coordinates");
});

it("retains annotation and explicit formatting semantics and does not treat spaces as empty input", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  const content = {kind: "literal" as const, input: "old", value: "old"};
  editor.set(0, 0, {content, note: {author: "Ada", text: "retained"}});
  editor.set(1, 0, {content, format: {bold: true}});
  const before = editor.finish().cells;
  const result = prepareCellInputs(before, [0, 1, 2].map(row => ({row, col: 0, input: row === 2 ? " " : ""})), settings);
  expect(readStoredCell(result.cells, 0, 0)).toEqual({present: true, value: {
    content: {kind: "literal", input: "", value: null}, note: {author: "Ada", text: "retained"},
  }});
  expect(readStoredCell(result.cells, 1, 0)).toEqual({present: true, value: {
    content: {kind: "literal", input: "", value: null}, format: {bold: true},
  }});
  expect(readStoredCell(result.cells, 2, 0)).toMatchObject({present: true, value: {content: {input: " "}}});
});
