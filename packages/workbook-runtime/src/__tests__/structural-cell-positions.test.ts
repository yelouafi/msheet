import { expect, it } from "vitest";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralCellPositions } from "../features/structural-cell-positions";
import { CellEditor, storedCells, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("matches fixed-length array shifts for every point and interval in small axes", () => {
  for (let size = 1; size <= 8; size++) for (const kind of ["insert", "delete"] as const) {
    for (let index = 0; index < size; index++) for (let count = 1; count <= size + 2; count++) {
      const splice = new AxisSplice(kind, size, index, count);
      const labels: (number | null)[] = Array.from({length: size}, (_, i) => i);
      if (kind === "insert") labels.splice(index, 0, ...Array<null>(count).fill(null));
      else labels.splice(index, count);
      while (labels.length < size) labels.push(null);
      labels.length = size;
      expect(splice.nextSize).toBe(labels.length);
      for (let i = 0; i < size; i++) expect(splice.mapIndex(i)).toBe(labels.includes(i) ? labels.indexOf(i) : null);
      for (let first = 0; first < size; first++) for (let last = first; last < size; last++) {
        const survivors = labels.flatMap((label, position) => label !== null && label >= first && label <= last ? [position] : []);
        expect(splice.mapInterval(first, last)).toEqual(survivors.length ? [survivors[0], survivors.at(-1)] : null);
      }
    }
  }
});

it("rejects invalid dimensions and overflow and handles safe-integer boundaries exactly", () => {
  for (const args of [
    ["insert", 0, 0, 1], ["insert", 3, 3, 1], ["delete", 3, 3, 1],
    ["insert", 3, 4, 1], ["insert", 3, 0, 0], ["insert", 3, 0.5, 1],
    ["insert", Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER - 1, 2], ["wrong", 3, 0, 1],
  ] as const) expect(() => new AxisSplice(args[0] as "insert", args[1], args[2], args[3])).toThrow(TypeError);
  const splice = new AxisSplice("insert", Number.MAX_SAFE_INTEGER - 1, 0, 1);
  expect(splice.mapIndex(Number.MAX_SAFE_INTEGER - 2)).toBeNull();
  expect(splice.mapIndex(Number.MAX_SAFE_INTEGER - 3)).toBe(Number.MAX_SAFE_INTEGER - 2);
  expect(() => splice.mapIndex(Number.MAX_SAFE_INTEGER - 1)).toThrow(TypeError);
  expect(() => splice.mapInterval(2, 1)).toThrow(TypeError);
});

const blank = {kind: "literal" as const, input: "", value: null};
const tailRecords: {name: string; cell: AuthoredCell}[] = [
  {name: "literal", cell: {content: {kind: "literal", input: "last-sale", value: "last-sale"}}},
  {name: "formula", cell: {content: {kind: "formula", formula: "=1+2"}}},
  {name: "format", cell: {content: blank, format: {bold: true}}},
  {name: "note", cell: {content: blank, note: {author: "A", text: "keep"}}},
  {name: "hyperlink", cell: {content: blank, hyperlink: {kind: "external", target: "https://example.com"}}},
];
it.each((["row", "col"] as const).flatMap(axis => tailRecords.flatMap(record => [
  {index: 1, count: 1, tail: 5}, {index: 1, count: 2, tail: 4}, {index: 4, count: 2, tail: 4},
].map(splice => ({axis, ...record, ...splice})))))
("rejects $axis insertion at $index count $count discarding a $name record at $tail", ({axis, cell, index, count, tail}) => {
  const position = (i: number): [number, number] => axis === "row" ? [i, 7] : [7, i];
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(...position(1), {content: {kind: "literal", input: "first-sale", value: "first-sale"}});
  editor.set(...position(tail), cell);
  const source = editor.finish().cells, captured = [...storedCells(source)];
  expect(captured).toHaveLength(2);
  expect(() => prepareStructuralCellPositions(source, axis, new AxisSplice("insert", 6, index, count), budget()))
    .toThrow(new TypeError("Inserting rows/columns would discard existing cells at the end of the sheet."));
  expect([...storedCells(source)]).toEqual(captured);
  expect(readStoredCell(source, ...position(tail))).toEqual({present: true, value: cell});
});

it("relocates safely and intentionally deletes records without mutating retained stores", () => {
  for (const axis of ["row", "col"] as const) {
    const editor = new CellEditor<AuthoredCell>(null);
    const position = (i: number): readonly [number, number] => axis === "row" ? [i, 7] : [7, i];
    for (let i = 0; i < 3; i++) editor.set(...position(i), {
      content: {kind: "formula", formula: `=$A$${i + 1}`}, format: {bold: true}, note: {author: "A", text: String(i)},
    });
    const original = editor.finish().cells, captured = [...storedCells(original)];
    expect(captured).toHaveLength(3);
    const inserted = prepareStructuralCellPositions(original, axis, new AxisSplice("insert", 6, 2, 3), budget());
    expect([...storedCells(inserted.cells)]).toHaveLength(3);
    expect(readStoredCell(inserted.cells, ...position(2)).present).toBe(false);
    const old = readStoredCell(original, ...position(2)), moved = readStoredCell(inserted.cells, ...position(5));
    expect(moved).toEqual(old);
    if (!old.present || !moved.present) throw new Error("Expected authored records");
    expect(moved.value).toBe(old.value);
    const restored = prepareStructuralCellPositions(inserted.cells, axis, new AxisSplice("delete", 6, 2, 3), budget());
    expect([...storedCells(restored.cells)]).toEqual(captured);
    const full = new CellEditor<AuthoredCell>(original);
    for (let i = 3; i < 6; i++) full.set(...position(i), {content: blank, note: {author: "A", text: String(i)}});
    const fullSource = full.finish().cells, fullCaptured = [...storedCells(fullSource)];
    expect(fullCaptured).toHaveLength(6);
    const removed = prepareStructuralCellPositions(fullSource, axis, new AxisSplice("delete", 6, 1, 3), budget());
    expect([...storedCells(removed.cells)].map(([, , cell]) => cell.note?.text)).toEqual(["0", "4", "5"]);
    expect([...storedCells(fullSource)]).toEqual(fullCaptured);
    expect([...storedCells(original)]).toEqual(captured);
  }
});

it("bounds sparse relocation and leaves its source intact after exhaustion", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(500_000, 16383, {content: {kind: "literal", input: "Far", value: "Far"}});
  const original = editor.finish().cells, splice = new AxisSplice("insert", 500_002, 0, 1);
  const result = prepareStructuralCellPositions(original, "row", splice, budget({maxCellReads: 2, maxMaterializedCells: 2}));
  expect(readStoredCell(result.cells, 500_001, 16383)).toEqual(readStoredCell(original, 500_000, 16383));
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralCellPositions(original, "row", splice, budget(limits))).toThrow("Calculation limit");
  expect([...storedCells(original)]).toHaveLength(1);
  expect(readStoredCell(original, 500_000, 16383).present).toBe(true);
});
