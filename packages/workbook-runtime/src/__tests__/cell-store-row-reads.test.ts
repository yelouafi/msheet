import {expect, it} from "vitest";
import {CellEditor, readStoredCell} from "../internal/cell-store";

it("keeps base row reads separate from pending writes, missing rows and canceled edits", () => {
  const initial = new CellEditor<number>(null);
  for (const row of [0, 16, 2 ** 32, Number.MAX_SAFE_INTEGER]) {
    initial.set(row, 0, row);
    initial.set(row, 16, row + 1);
  }
  const base = initial.finish().cells;
  const editor = new CellEditor(base);
  for (const row of [0, 1, 16, 2 ** 32, Number.MAX_SAFE_INTEGER, 1, 0]) {
    for (const col of [0, 16, 1, 0]) expect(editor.read(row, col)).toEqual(readStoredCell(base, row, col));
  }
  editor.set(0, 0, 42);
  expect(editor.read(0, 0)).toEqual({present: true, value: 42});
  expect(editor.read(0, 16)).toEqual({present: true, value: 1});
  editor.delete(0, 0);
  expect(editor.read(0, 0)).toEqual({present: false});
  editor.set(0, 0, 0);
  editor.set(1, 0, 5);
  editor.delete(1, 0);
  for (const bad of [-1, NaN, Infinity, 0.5]) {
    expect(() => editor.read(bad, 0)).toThrow(RangeError);
    expect(() => editor.read(0, bad)).toThrow(RangeError);
    expect(() => editor.delete(bad, 0)).toThrow(RangeError);
  }
  const result = editor.finish();
  expect(result.cells).toBe(base); expect(result.changes).toHaveLength(0);
});
