import {expect, it} from "vitest";
import type {AxisFormatRun} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookHistoryChange} from "../index";
import {strictReload} from "./helpers/strict-reload";
const sheetId = "sheet-1";
function load(rowFormats: AxisFormatRun[], columnFormats: AxisFormatRun[]) {
  const seed = createWorkbookRuntime({rows: 40, cols: 26}, () => {}), document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    ...(rowFormats.length ? {rowFormats} : {}), ...(columnFormats.length ? {columnFormats} : {})}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
const run = (start: number, end: number): AxisFormatRun => ({start, end, format: {bold: true}});
const field = (axis: "row" | "column") => axis === "row" ? "rowFormats" : "columnFormats";
for (const axis of ["row", "column"] as const) {
  it(`${axis} insertion at zero inherits nothing and shifts the first formatted position`, async () => {
    const runtime = load([run(0, 0)], [run(0, 0)]);
    try {
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 0, count: 1})).status).toBe("committed");
      const snapshot = runtime.snapshot(), sheet = snapshot.document().sheets[sheetId];
      expect(sheet[field(axis)]).toEqual([{start: 1, end: 1, format: {bold: true}}]);
      expect(sheet[axis === "row" ? "columnFormats" : "rowFormats"]).toEqual([{start: 0, end: 0, format: {bold: true}}]);
      expect(snapshot.format(sheetId, {row: 2, col: 2}).format).toEqual({textColor: {hex: "#000000"}});
      expect(snapshot.format(sheetId, axis === "row" ? {row: 0, col: 2} : {row: 2, col: 0}).format).toEqual({textColor: {hex: "#000000"}});
      expect(snapshot.format(sheetId, axis === "row" ? {row: 1, col: 2} : {row: 2, col: 1}).format).toEqual({bold: true, textColor: {hex: "#000000"}});
      strictReload(runtime, {});
    } finally {runtime.dispose();}
  });
  it(`${axis} insertion omits coverage clipped entirely past the worksheet limit`, async () => {
    const runtime = load([run(1048575, 1048575)], [run(16383, 16383)]), before = runtime.snapshot().document();
    try {
      const result = await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 0, count: 1});
      expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected splice commit");
      const sheet = runtime.snapshot().document().sheets[sheetId];
      expect(Object.hasOwn(sheet, field(axis))).toBe(false);
      expect(sheet[axis === "row" ? "columnFormats" : "rowFormats"]).toEqual(axis === "row"
        ? [{start: 16383, end: 16383, format: {bold: true}}] : [{start: 1048575, end: 1048575, format: {bold: true}}]);
      strictReload(runtime, {});
      expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
      expect(Object.hasOwn(runtime.snapshot().document().sheets[sheetId], field(axis))).toBe(false);
    } finally {runtime.dispose();}
  });
  it.each([
    {operation: "insert" as const, index: 6, expected: [{start: 3, end: 7, format: {bold: true}}, {start: 8, end: 10, format: {italic: true}}]},
    {operation: "delete" as const, index: 5, expected: [{start: 3, end: 4, format: {bold: true}}, {start: 5, end: 6, format: {italic: true}}]},
  ])(`${axis} $operation projects differently formatted neighbours without merging`, async ({operation, index, expected}) => {
    const original = [{start: 3, end: 5, format: {bold: true}}, {start: 6, end: 8, format: {italic: true}}];
    const runtime = load(original, original), before = runtime.snapshot();
    try {
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count: 2})).status).toBe("committed");
      const sheet = runtime.snapshot().document().sheets[sheetId];
      expect(sheet[field(axis)]).toHaveLength(2);
      expect(sheet[field(axis)]).toEqual(expected);
      expect(sheet[axis === "row" ? "columnFormats" : "rowFormats"]).toEqual(original);
      expect(before.document().sheets[sheetId][field(axis)]).toEqual(original);
      strictReload(runtime, {});
    } finally {runtime.dispose();}
  });
  it.each([
    {p: 0, n: 1, expected: [run(4, 6)]}, {p: 0, n: 3, expected: [run(6, 8)]},
    {p: 3, n: 1, expected: [run(4, 6)]}, {p: 3, n: 3, expected: [run(6, 8)]},
    {p: 4, n: 1, expected: [run(3, 6)]}, {p: 4, n: 3, expected: [run(3, 8)]},
    {p: 6, n: 1, expected: [run(3, 6)]}, {p: 6, n: 3, expected: [run(3, 8)]},
    {p: 7, n: 1, expected: [run(3, 5)]}, {p: 7, n: 3, expected: [run(3, 5)]},
  ])(`${axis} insert at $p by $n inherits p-1 and preserves the cross axis`, async ({p, n, expected}) => {
    const runtime = load([run(3, 5)], [run(3, 5)]), before = runtime.snapshot();
    try {
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: p, count: n})).status).toBe("committed");
      const sheet = runtime.snapshot().document().sheets[sheetId];
      expect(sheet[field(axis)]).toEqual(expected);
      expect(sheet[axis === "row" ? "columnFormats" : "rowFormats"]).toEqual([run(3, 5)]);
      expect([sheet.gridRows, sheet.gridCols]).toEqual(axis === "row" ? n === 1 ? [41, 26] : [43, 26] : n === 1 ? [40, 27] : [40, 29]);
      expect(before.document().sheets[sheetId][field(axis)]).toEqual([run(3, 5)]);
      strictReload(runtime, {});
    } finally {runtime.dispose();}
  });
  it.each([
    {p: 2, n: 2, expected: [run(2, 3)]}, {p: 5, n: 2, expected: [run(3, 4)]},
    {p: 3, n: 3, expected: undefined}, {p: 4, n: 1, expected: [run(3, 4)]},
  ])(`${axis} delete at $p by $n trims or drops coverage`, async ({p, n, expected}) => {
    const runtime = load([run(3, 5)], [run(3, 5)]);
    try {
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "delete", index: p, count: n})).status).toBe("committed");
      const sheet = runtime.snapshot().document().sheets[sheetId];
      expect(sheet[field(axis)]).toEqual(expected);
      expect(Object.hasOwn(sheet, field(axis))).toBe(expected !== undefined);
      expect(runtime.snapshot().document().sheets[sheetId][axis === "row" ? "columnFormats" : "rowFormats"]).toEqual([run(3, 5)]);
      strictReload(runtime, {});
    } finally {runtime.dispose();}
  });
  it(`${axis} deletion coalesces newly adjacent equals`, async () => {
    const runtime = load([run(3, 4), run(7, 8)], [run(3, 4), run(7, 8)]);
    try {
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "delete", index: 5, count: 2})).status).toBe("committed");
      expect(runtime.snapshot().document().sheets[sheetId][field(axis)]).toEqual([run(3, 6)]);
      strictReload(runtime, {});
    } finally {runtime.dispose();}
  });
}

it("clips insertion at worksheet maxima while keeping formats beyond the finite grid", async () => {
  const runtime = load([run(1048572, 1048575)], [run(16380, 16383)]);
  try {
    for (const axis of ["row", "column"] as const) expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 0, count: 1})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.rowFormats).toEqual([run(1048573, 1048575)]); expect(sheet.columnFormats).toEqual([run(16381, 16383)]);
    strictReload(runtime, {});
  } finally {runtime.dispose();}
});

it("matches an independent per-index splice reference with strict reload each step and exact undo-all", async () => {
  const runtime = load([run(3, 5), run(9, 12)], [run(3, 5), run(9, 12)]), initial = runtime.snapshot().document();
  const reference = {row: Array.from({length: 256}, (_, i) => i >= 3 && i <= 5 || i >= 9 && i <= 12),
    column: Array.from({length: 256}, (_, i) => i >= 3 && i <= 5 || i >= 9 && i <= 12)};
  // This reference expands only in the test, using ordinary Array.splice and
  // reconstructing intervals by a scan rather than the production projection.
  const intervals = (values: boolean[]) => {
    const result: AxisFormatRun[] = [];
    for (let i = 0; i < values.length; i++) if (values[i]) {
      const start = i; while (i + 1 < values.length && values[i + 1]) i++;
      result.push({start, end: i, format: {bold: true}});
    }
    return result.length ? result : undefined;
  };
  let seed = 1751;
  const next = () => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0);
  const histories: WorkbookHistoryChange[] = [];
  try {
    for (let step = 0; step < 60; step++) {
      const axis = next() % 3 === 0 ? "row" : "column", operation = next() % 3 === 0 ? "insert" : "delete";
      const index = next() % 20, count = next() % 3 + 1, values = reference[axis];
      if (operation === "insert") {values.splice(index, 0, ...Array<boolean>(count).fill(index > 0 && values[index - 1])); values.length = 256;}
      else {values.splice(index, count); values.push(...Array<boolean>(count).fill(false));}
      const result = await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
      expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected splice commit");
      histories.push(result.commit.history);
      const sheet = runtime.snapshot().document().sheets[sheetId];
      expect(sheet.rowFormats).toEqual(intervals(reference.row)); expect(sheet.columnFormats).toEqual(intervals(reference.column));
      strictReload(runtime, {});
    }
    expect(histories).toHaveLength(60);
    for (const entry of histories.reverse()) expect((await runtime.restore(entry, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(initial);
  } finally {runtime.dispose();}
});

it("duplicates both axis catalogs without materializing cells", async () => {
  const runtime = load([run(3, 5)], [run(3, 16383)]);
  try {
    const command: WorkbookCommand = {kind: "sheet.duplicate", sheetId, beforeSheetId: null};
    expect((await runtime.execute(command)).status).toBe("committed");
    const doc = runtime.snapshot().document(); expect(doc.sheetOrder).toHaveLength(2);
    const copied = doc.sheets[doc.sheetOrder[1]];
    expect(copied.rowFormats).toEqual([run(3, 5)]); expect(copied.columnFormats).toEqual([run(3, 16383)]);
    expect(copied.cells).toEqual([]); strictReload(runtime, {});
  } finally {runtime.dispose();}
});
