import { CellEditor, readStoredCell, storedCells, type CellStore } from "../src/internal/cell-store";

// Run with Bun. Keep this outside the headless production tsconfig.
const results: Record<string, number | string>[] = [];
for (const count of [10_000, 100_000]) {
  let flat: Record<string, number> = {};
  let rows: Record<number, Record<number, number>> = {};
  let cells: CellStore<number> = null;
  const initial = new CellEditor<number>(null);
  for (let index = 0; index < count; index++) {
    const row = Math.floor(index / 100), col = index % 100;
    flat[`${row}:${col}`] = index;
    (rows[row] ??= {})[col] = index;
    initial.set(row, col, index);
  }
  cells = initial.finish().cells;
  function measure(label: string, operation: () => void) {
    const start = performance.now();
    operation();
    results.push({ cells: count, operation: label, milliseconds: Number((performance.now() - start).toFixed(2)) });
  }
  measure("flat record: 100 single edits", () => {
    for (let index = 0; index < 100; index++) flat = { ...flat, [`0:${index}`]: -index };
  });
  measure("row records: 100 single edits", () => {
    for (let index = 0; index < 100; index++) rows = { ...rows, 0: { ...rows[0], [index]: -index } };
  });
  measure("persistent tree: 100 single edits", () => {
    for (let index = 0; index < 100; index++) {
      const edit = new CellEditor(cells); edit.set(0, index, -index); cells = edit.finish().cells;
    }
  });
  measure("persistent tree: 10k rectangular writes", () => {
    const edit = new CellEditor(cells);
    for (let row = 0; row < 100; row++) for (let col = 0; col < 100; col++) edit.set(row, col, row + col);
    cells = edit.finish().cells;
  });
  let sum = 0;
  measure("persistent tree: 100k lookups", () => {
    for (let index = 0; index < 100_000; index++) {
      const value = readStoredCell(cells, Math.floor((index % count) / 100), index % 100);
      if (value.present) sum += value.value;
    }
  });
  measure("persistent tree: full iteration", () => {
    for (const [, , value] of storedCells(cells)) sum += value;
  });
  if (!Number.isFinite(sum)) throw Error("Invalid benchmark data");
}
console.log(JSON.stringify(results, null, 2));
