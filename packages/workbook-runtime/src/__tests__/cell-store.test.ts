import { describe, expect, it } from "vitest";
import { CellEditor, readStoredCell, storedCells, storedCellsInRange, type CellStore } from "../internal/cell-store";
import { changeNumeric, deleteNumeric, findNumeric, numericEntries, numericEntriesInRange, setNumeric, type NumericTree } from "../internal/numeric-tree";

describe("persistent numeric indexing", () => {
  it("distinguishes low-digit collisions, 32-bit and maximum safe keys", () => {
    const keys = [0, 16, 256, 4096, 2 ** 32, 2 ** 48, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER - 16];
    let tree: NumericTree<string> = null;
    for (const key of keys) tree = setNumeric(tree, key, String(key));
    for (const key of keys) expect(findNumeric(tree, key)?.value).toBe(String(key));
    const original = tree;
    for (const key of keys) {
      tree = deleteNumeric(tree, key);
      expect(findNumeric(tree, key)).toBeNull();
      expect(findNumeric(original, key)?.value).toBe(String(key));
    }
    expect(tree).toBeNull();
  });

  it("preserves branch depths when deleting one side of a deep collision", () => {
    let tree: NumericTree<number> = null;
    for (const key of [0, 16, 256, 1, 4096]) tree = setNumeric(tree, key, key);
    tree = deleteNumeric(tree, 1);
    tree = deleteNumeric(tree, 256);
    for (const key of [0, 16, 4096]) expect(findNumeric(tree, key)?.value).toBe(key);
    expect([...numericEntries(tree)].map(([key]) => key).sort((a, b) => a - b)).toEqual([0, 16, 4096]);
  });

  it("batches colliding keys with last-write-wins and atomic input rejection", () => {
    const original = setNumeric(null, 0, "original");
    const next = changeNumeric(original, [
      { key: 16, present: true, value: "discarded" },
      { key: Number.MAX_SAFE_INTEGER, present: true, value: "large" },
      { key: 16, present: false },
      { key: 256, present: true, value: "kept" },
      { key: 0, present: false },
    ]);
    expect(new Map(numericEntries(next))).toEqual(new Map([[256, "kept"], [Number.MAX_SAFE_INTEGER, "large"]]));
    expect(() => changeNumeric(original, [
      { key: 0, present: true, value: "partial" },
      { key: -1, present: false },
    ])).toThrow();
    expect(findNumeric(original, 0)?.value).toBe("original");
  });

  it.each([-1, 0.5, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1])("rejects invalid coordinate %s", (key) => {
    expect(() => setNumeric(null, key, 1)).toThrow(RangeError);
    expect(() => findNumeric(null, key)).toThrow(RangeError);
    expect(() => deleteNumeric(null, key)).toThrow(RangeError);
  });
});

describe("scoped cell edits", () => {
  it("shares sealed absence across missing reads and retained insertion/deletion effects", () => {
    const missing = readStoredCell<number>(null, 0, 0);
    expect(Reflect.set(missing, "present", true)).toBe(false);
    expect(Reflect.set(missing, "value", 99)).toBe(false);
    const initial = new CellEditor<number>(null);
    initial.set(0, 0, 1);
    initial.set(1, 0, 2);
    const inserted = initial.finish();
    for (const change of inserted.changes) expect(change.before).toBe(missing);
    const editor = new CellEditor(inserted.cells);
    editor.delete(0, 0);
    editor.delete(1, 0);
    const deletedRead = editor.read(0, 0);
    expect(deletedRead).toBe(missing);
    // A later replacement cannot mutate the previously exposed absence.
    editor.set(0, 0, 3);
    const result = editor.finish();
    expect(deletedRead).toEqual({present: false});
    expect(result.changes[1]!.after).toBe(missing);
    expect(readStoredCell(result.cells, 1, 0)).toBe(missing);
    expect(readStoredCell(result.cells, 0, 0)).toEqual({present: true, value: 3});
    expect(readStoredCell(inserted.cells, 1, 0)).toEqual({present: true, value: 2});
  });

  it("owns cell data, preserves retained reads, and revokes finished editors", () => {
    const first = new CellEditor<{ input: string }>(null);
    const input = { input: "before" };
    first.set(0, 0, input);
    input.input = "caller mutation";
    const initial = first.finish();
    const second = new CellEditor(initial.cells);
    second.set(0, 0, { input: "after" });
    expect(Reflect.set(second.read(0, 0), "present", false)).toBe(false);
    const next = second.finish();
    expect(readStoredCell(initial.cells, 0, 0)).toEqual({ present: true, value: { input: "before" } });
    expect(readStoredCell(next.cells, 0, 0)).toEqual({ present: true, value: { input: "after" } });
    expect(() => second.set(0, 1, { input: "late" })).toThrow("closed");
    expect(() => second.delete(0, 0)).toThrow("closed");
    expect(() => second.finish()).toThrow("closed");
    expect(Reflect.set(next.changes[0]!.after, "present", false)).toBe(false);
  });

  it("reads owned payloads through pending writes, deletion and cancellation", () => {
    const initial = new CellEditor<{nested: {text: string}}>(null);
    initial.set(2, 3, {nested: {text: "base"}});
    const base = initial.finish().cells;
    const editor = new CellEditor(base);
    const retained = editor.readValue(2, 3)!;
    const input = {nested: {text: "pending"}};
    editor.set(2, 3, input);
    const pending = editor.readValue(2, 3)!;
    input.nested.text = "caller mutation";
    expect(pending.nested.text).toBe("pending");
    expect(Object.isFrozen(pending.nested)).toBe(true);
    expect(editor.readValue(2, 3)).toBe(pending);
    expect(editor.read(2, 3)).toEqual({present: true, value: pending});
    editor.delete(2, 3);
    expect(editor.readValue(2, 3)).toBeUndefined();
    editor.set(2, 3, retained);
    expect(editor.readValue(2, 3)).toBe(retained);
    expect(editor.finish().cells).toBe(base);
    expect(pending.nested.text).toBe("pending");
    expect(retained.nested.text).toBe("base");
    expect(() => editor.readValue(-1, 0)).toThrow();
    expect(() => editor.readValue(0, 0.5)).toThrow();
    const scalar = new CellEditor<number | undefined>(null);
    scalar.set(0, 0, 0);
    scalar.set(0, 1, undefined);
    expect(scalar.readValue(0, 0)).toBe(0);
    expect(scalar.readValue(0, 1)).toBeUndefined();
    expect(scalar.read(0, 1).present).toBe(true);
    expect(scalar.read(0, 2).present).toBe(false);
  });

  it("records net effects and collapses fully canceled edits to the base version", () => {
    const initial = new CellEditor<number>(null);
    initial.set(0, 0, 1);
    const base = initial.finish().cells;
    const cancel = new CellEditor(base);
    cancel.set(0, 0, 2);
    cancel.set(0, 0, 1);
    cancel.set(9, 9, 7);
    cancel.delete(9, 9);
    expect(cancel.finish()).toEqual({ cells: base, changes: [] });
    const editor = new CellEditor(base);
    editor.set(0, 0, 2);
    editor.set(0, 0, 3);
    editor.delete(4, 4);
    const result = editor.finish();
    expect(result.changes).toEqual([{
      row: 0, col: 0, before: { present: true, value: 1 }, after: { present: true, value: 3 },
    }]);
  });

  it("shares untouched rows and isolates failed writes", () => {
    const initial = new CellEditor<number>(null);
    for (let row = 0; row < 100; row++) initial.set(row, 0, row);
    const base = initial.finish().cells;
    const editor = new CellEditor(base);
    expect(() => editor.set(0, 0, new Map() as never)).toThrow();
    expect(editor.read(0, 0)).toEqual({ present: true, value: 0 });
    editor.set(0, 0, 999);
    const after = editor.finish().cells;
    for (let row = 1; row < 100; row++) expect(findNumeric(after, row)).toBe(findNumeric(base, row));
  });

  it("allocates a bounded number of index nodes for a single edit", () => {
    const build = new CellEditor<number>(null);
    for (let row = 0; row < 128; row++) for (let col = 0; col < 32; col++) build.set(row, col, row + col);
    const before = build.finish().cells;
    const edit = new CellEditor(before);
    edit.set(64, 16, -1);
    const after = edit.finish().cells;
    function collect(tree: NumericTree<unknown>, nodes: Set<object>): void {
      if (!tree || nodes.has(tree)) return;
      nodes.add(tree);
      if (tree.kind === "branch") for (const child of tree.children) collect(child, nodes);
    }
    function allNodes(cells: CellStore<number>): Set<object> {
      const nodes = new Set<object>();
      collect(cells, nodes);
      for (const [, columns] of numericEntries(cells)) collect(columns, nodes);
      return nodes;
    }
    const oldNodes = allNodes(before);
    const newNodes = [...allNodes(after)].filter(node => !oldNodes.has(node));
    // Two radix paths, each at most fourteen digits for safe-integer indices,
    // plus a leaf. The bound does not depend on the number of populated cells.
    expect(newNodes.length).toBeLessThanOrEqual(30);
    expect(oldNodes.size).toBeGreaterThan(4096);
  });

  it("matches an independent map across seeded batches and preserves all retained versions", () => {
    let cells: CellStore<number> = null;
    const model = new Map<string, number>();
    const retained: { cells: CellStore<number>; model: Map<string, number> }[] = [];
    let seed = 314159;
    function random() { seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed; }
    for (let batch = 0; batch < 100; batch++) {
      const before = new Map(model);
      const editor: CellEditor<number> = new CellEditor<number>(cells);
      for (let edit = 0; edit < 20; edit++) {
        const row = random() % 43;
        const col = random() % 37;
        const key = `${row}:${col}`;
        if (random() % 3 === 0) { editor.delete(row, col); model.delete(key); }
        else { const value = random() % 100; editor.set(row, col, value); model.set(key, value); }
      }
      const result = editor.finish();
      cells = result.cells;
      const differences = new Set([...before.keys(), ...model.keys()].filter(key => before.get(key) !== model.get(key)));
      expect(new Set(result.changes.map(change => `${change.row}:${change.col}`))).toEqual(differences);
      for (const change of result.changes) {
        const key = `${change.row}:${change.col}`;
        expect(change.before).toEqual(before.has(key) ? { present: true, value: before.get(key) } : { present: false });
        expect(change.after).toEqual(model.has(key) ? { present: true, value: model.get(key) } : { present: false });
      }
      expect(new Map([...storedCells(cells)].map(([row, col, value]) => [`${row}:${col}`, value]))).toEqual(model);
      retained.push({ cells, model: new Map(model) });
    }
    for (const snapshot of retained) {
      expect(new Map([...storedCells(snapshot.cells)].map(([row, col, value]) => [`${row}:${col}`, value]))).toEqual(snapshot.model);
    }
  });
});


describe("sparse range traversal", () => {
  it("matches independent filtering across radix boundaries and safe-integer extremes", () => {
    const keys = new Set([0, 1, 15, 16, 17, 255, 256, 257, 2 ** 32, 2 ** 48,
      Number.MAX_SAFE_INTEGER - 16, Number.MAX_SAFE_INTEGER - 1, Number.MAX_SAFE_INTEGER]);
    let seed = 12345;
    for (let i = 0; i < 200; i++) {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      keys.add(seed * 2 ** 20 + i);
    }
    const tree = changeNumeric<number>(null, [...keys].map(key => ({key, present: true as const, value: key})));
    const ordered = [...numericEntries(tree)];
    for (const key of keys) {
      const minimum = Math.max(0, key - 17), maximum = Math.min(Number.MAX_SAFE_INTEGER, key + 17);
      expect([...numericEntriesInRange(tree, minimum, maximum)]).toEqual(ordered.filter(([id]) => id >= minimum && id <= maximum));
      expect([...numericEntriesInRange(tree, key, key)]).toEqual([[key, key]]);
    }
    expect([...numericEntriesInRange(tree, 1, 0)]).toEqual([]);
    expect([...numericEntriesInRange(tree, 0, Number.MAX_SAFE_INTEGER)]).toEqual(ordered);
  });

  it("prunes unrelated radix branches for a single-coordinate lookup", () => {
    const tree = changeNumeric<number>(null, Array.from({length: 4096}, (_, key) => ({key, present: true as const, value: key})));
    let visitedBranches = 0;
    function instrument(node: NumericTree<number>): NumericTree<number> {
      if (!node || node.kind === "leaf") return node;
      const children = node.children.map(instrument);
      return {kind: "branch", get children() { visitedBranches++; return children; }};
    }
    const measured = instrument(tree);
    expect([...numericEntriesInRange(measured, 2048, 2048)]).toEqual([[2048, 2048]]);
    expect(visitedBranches).toBe(3);
  });

  it("traverses only cells within inclusive row and column bounds", () => {
    const editor = new CellEditor<number>(null);
    for (const row of [0, 16, 256, Number.MAX_SAFE_INTEGER]) {
      for (const col of [0, 16, 256, Number.MAX_SAFE_INTEGER]) editor.set(row, col, row);
    }
    const cells = editor.finish().cells;
    expect([...storedCellsInRange(cells, 16, 16, 256, 256)])
      .toEqual([...storedCells(cells)].filter(([row, col]) => row >= 16 && row <= 256 && col >= 16 && col <= 256));
    expect([...storedCellsInRange(cells, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)])
      .toEqual([[Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER]]);
    expect([...storedCellsInRange(cells, 0, 1, 1, 0)]).toEqual([]);
    expect(() => [...storedCellsInRange(cells, -1, 0, 1, 1)]).toThrow(RangeError);
    expect(() => [...numericEntriesInRange(null, 0, Infinity)]).toThrow(RangeError);
  });
});
