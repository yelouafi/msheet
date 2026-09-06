import { describe, expect, it } from "vitest";
import { createEmptyWorkbook } from "../model/create-workbook";
import { prepareCellInputs } from "../features/cell-input";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";

const settings = createEmptyWorkbook().document.settings;

describe("authored cell input preparation", () => {
  it("uses shared input semantics and separates formulas from calculated values", () => {
    const prepared = prepareCellInputs(null, [
      { row: 0, col: 0, input: "12.5%" },
      { row: 1, col: 0, input: "TRUE" },
      { row: 2, col: 0, input: "=A1*2" },
      { row: 3, col: 0, input: "text" },
    ], settings);
    expect(prepared.changes).toHaveLength(4);
    expect(prepared.requiredRows).toBe(4);
    expect(prepared.requiredCols).toBe(1);
    const first = readStoredCell(prepared.cells, 0, 0);
    const formula = readStoredCell(prepared.cells, 2, 0);
    if (!first.present || !formula.present) throw Error("Missing cells");
    expect(first.value.content).toMatchObject({ kind: "literal", value: { kind: "number", value: 0.125 } });
    expect(first.value.format?.displayFormat).toBe("0.#%");
    expect(formula.value.content).toEqual({ kind: "formula", formula: "=A1*2" });
    expect(Object.hasOwn(formula.value, "value")).toBe(false);
  });

  it("preserves durable metadata and removes inferred formats when input changes", () => {
    const initial = prepareCellInputs(null, [{ row: 0, col: 0, input: "5%" }], settings);
    const edit = new CellEditor<AuthoredCell>(initial.cells);
    const cell = edit.read(0, 0);
    if (!cell.present) throw Error("Missing cell");
    edit.set(0, 0, { ...cell.value, note: { author: "test", text: "keep" } });
    const base = edit.finish().cells;
    const next = prepareCellInputs(base, [{ row: 0, col: 0, input: "text" }], settings);
    const after = readStoredCell(next.cells, 0, 0);
    if (!after.present) throw Error("Missing cell");
    expect(after.value.note).toEqual({ author: "test", text: "keep" });
    expect(after.value.format?.displayFormat).toBeUndefined();
    expect(readStoredCell(base, 0, 0)).not.toEqual(after);
  });

  it("normalizes localized literal input without sharing mutable parsed data", () => {
    const french = createEmptyWorkbook({ settings: { locale: "fr-FR", decimalSeparator: "," } }).document.settings;
    const prepared = prepareCellInputs(null, [{ row: 0, col: 0, input: "12,5" }], french);
    const cell = readStoredCell(prepared.cells, 0, 0);
    if (!cell.present) throw Error("Missing cell");
    expect(cell.value.content).toMatchObject({ kind: "literal", value: { kind: "number", value: 12.5 } });
    expect(Reflect.set(cell.value.content, "input", "changed")).toBe(false);
  });

  it("rejects a malformed batch without modifying any existing cells", () => {
    const initial = prepareCellInputs(null, [{ row: 0, col: 0, input: "before" }], settings);
    expect(() => prepareCellInputs(initial.cells, [
      { row: 0, col: 0, input: "partial" }, { row: -1, col: 0, input: "invalid" },
    ], settings)).toThrow();
    const cell = readStoredCell(initial.cells, 0, 0);
    if (!cell.present) throw Error("Missing cell");
    expect(cell.value.content).toMatchObject({ input: "before" });
  });

  it("elides equivalent retyping and fully canceled input batches", () => {
    const initial = prepareCellInputs(null, [{ row: 0, col: 0, input: "12.5%" }], settings);
    const same = prepareCellInputs(initial.cells, [{ row: 0, col: 0, input: "12.5%" }], settings);
    expect(same.changes).toEqual([]);
    expect(same.cells).toBe(initial.cells);
    const canceled = prepareCellInputs(initial.cells, [
      { row: 0, col: 0, input: "2" }, { row: 0, col: 0, input: "12.5%" },
    ], settings);
    expect(canceled.changes).toEqual([]);
    expect(canceled.cells).toBe(initial.cells);
  });
});
