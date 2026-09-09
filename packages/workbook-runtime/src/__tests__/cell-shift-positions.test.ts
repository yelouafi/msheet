import { expect, it } from "vitest";
import { CellShift } from "../internal/cell-shift";
import { prepareCellShiftPositions } from "../features/cell-shift-positions";
import { CellEditor, readStoredCell, storedCells } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("relocates only the selected lane, retaining every cell-owned field and the source store", () => {
  for (const axis of ["row", "col"] as const) {
    const pos = (a: number, b: number): [number, number] => axis === "row" ? [a, b] : [b, a];
    const editor = new CellEditor<AuthoredCell>(null);
    for (let i = 0; i < 4; i++) for (let lane = 0; lane < 3; lane++) editor.set(...pos(i, lane), {
      content: {kind: "formula", formula: `=A${i + 1}`}, format: {bold: true}, note: {author: "A", text: `${i}/${lane}`},
    });
    const source = editor.finish().cells, captured = [...storedCells(source)];
    const inserted = prepareCellShiftPositions(source, new CellShift("insert", axis, 6, 1, 2, 1, 1), budget());
    expect(readStoredCell(inserted.cells, ...pos(1, 1)).present).toBe(false);
    const original = readStoredCell(source, ...pos(1, 1)), moved = readStoredCell(inserted.cells, ...pos(3, 1));
    expect(moved).toEqual(original);
    if (original.present && moved.present) expect(moved.value).toBe(original.value);
    for (const lane of [0, 2]) for (let i = 0; i < 4; i++)
      expect(readStoredCell(inserted.cells, ...pos(i, lane))).toEqual(readStoredCell(source, ...pos(i, lane)));
    const restored = prepareCellShiftPositions(inserted.cells, new CellShift("delete", axis, 6, 1, 2, 1, 1), budget());
    expect([...storedCells(restored.cells)]).toEqual(captured);
    expect([...storedCells(source)]).toEqual(captured);
  }
});

it("rejects insertion overflow even for format-only records and never changes the retained source", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 1, {content: {kind: "literal", input: "", value: null}, note: {author: "A", text: "keep"}});
  editor.set(4, 1, {content: {kind: "literal", input: "", value: null}, format: {bold: true}});
  const source = editor.finish().cells, captured = [...storedCells(source)];
  expect(() => prepareCellShiftPositions(source, new CellShift("insert", "row", 5, 1, 1, 1, 1), budget())).toThrow("discard");
  expect([...storedCells(source)]).toEqual(captured);
  const removed = prepareCellShiftPositions(source, new CellShift("delete", "row", 5, 0, 5, 1, 1), budget());
  expect([...storedCells(removed.cells)]).toEqual([]);
});

it("bounds sparse work independently of the shifted span and preserves state on exhaustion", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(100_000_000, 1, {content: {kind: "literal", input: "", value: null}, note: {author: "A", text: "far"}});
  const source = editor.finish().cells, shift = new CellShift("insert", "row", 1_000_000_000, 0, 1, 1, 1);
  const next = prepareCellShiftPositions(source, shift, budget({maxCellReads: 2, maxMaterializedCells: 2}));
  expect(readStoredCell(next.cells, 100_000_001, 1)).toEqual(readStoredCell(source, 100_000_000, 1));
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareCellShiftPositions(source, shift, budget(limits))).toThrow("Calculation limit");
  expect(readStoredCell(source, 100_000_000, 1).present).toBe(true);
});
