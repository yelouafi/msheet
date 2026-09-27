import {expect, it} from "vitest";
import {createEmptyWorkbook} from "../model/create-workbook";
import {prepareCellInputs} from "../features/cell-input";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
const settings = createEmptyWorkbook().document.settings;
function cell(cells: Parameters<typeof readStoredCell<AuthoredCell>>[0], row: number) {
  const result = readStoredCell(cells, row, 0);
  if (!result.present) throw Error("Missing cell");
  return result.value;
}
it("shares frozen repeated input while isolating destination annotations and later edits", () => {
  const initial = prepareCellInputs(null, [0, 1, 2].map(row => ({row, col: 0, input: "old"})), settings);
  const editor = new CellEditor(initial.cells);
  editor.set(2, 0, {...cell(initial.cells, 2), note: {author: "Ada", text: "retain"}});
  const before = editor.finish().cells;
  const prepared = prepareCellInputs(before, [0, 1, 2, 3].map(row => ({row, col: 0, input: "repeated"})), settings);
  expect(cell(prepared.cells, 0).content).toBe(cell(prepared.cells, 3).content);
  expect(cell(prepared.cells, 2).content).toBe(cell(prepared.cells, 3).content);
  expect(cell(prepared.cells, 2).note).toEqual({author: "Ada", text: "retain"});
  expect(cell(prepared.cells, 3).note).toBeUndefined();
  expect(Reflect.set(cell(prepared.cells, 3).content, "input", "mutated")).toBe(false);
  const edited = prepareCellInputs(prepared.cells, [{row: 3, col: 0, input: "changed"}], settings);
  expect(cell(edited.cells, 0).content).toMatchObject({input: "repeated"});
  expect(cell(prepared.cells, 3).content).toMatchObject({input: "repeated"});
  expect(cell(before, 0).content).toMatchObject({input: "old"});
});
it("keeps explicit text, apostrophes and destination formats out of incompatible cache entries", () => {
  const initial = prepareCellInputs(null, [{row: 0, col: 0, input: "5%"}], settings);
  const result = prepareCellInputs(initial.cells, [
    {row: 0, col: 0, input: "text"},
    {row: 1, col: 0, input: "12"}, {row: 2, col: 0, input: "12", interpretation: "text"},
    {row: 3, col: 0, input: "'quoted"}, {row: 4, col: 0, input: "'quoted", interpretation: "text"},
    {row: 5, col: 0, input: "12"}, {row: 6, col: 0, input: "'quoted"},
  ], settings);
  expect(cell(result.cells, 0).format?.displayFormat).toBeUndefined();
  expect(cell(result.cells, 1).content).toMatchObject({value: {kind: "number", value: 12}});
  expect(cell(result.cells, 2).content).toMatchObject({value: "12"});
  expect(cell(result.cells, 3).content).toMatchObject({value: "quoted"});
  expect(cell(result.cells, 4).content).toMatchObject({value: "'quoted"});
  expect(cell(result.cells, 1)).toBe(cell(result.cells, 5));
  expect(cell(result.cells, 3)).toBe(cell(result.cells, 6));
});
