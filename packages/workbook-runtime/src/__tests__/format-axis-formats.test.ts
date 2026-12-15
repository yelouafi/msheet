import {expect, it} from "vitest";
import {resolveAuthoredCellFormat} from "@msheet/core/axis-formats";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import type {CellRange} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument, type CellFormattingPatch} from "../index";
import {prepareFormatAxisFormats} from "../features/format-axis-formats";
import {resolveWholeAxisRanges} from "../features/whole-axis-ranges";
import {CalculationLimitError, createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";

const id = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col): CellRange => ({start: {row, col}, end: {row: endRow, col: endCol}});
const row = (r: number) => area(r, 0, r, 16383);
const column = (c: number) => area(0, c, 1048575, c);
const whole = area(0, 0, 1048575, 16383);
function document(): WorkbookDocument {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const result = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose(); return result;
}
function load(doc: unknown = document(), calculationLimits = {}) {
  const result = loadWorkbookRuntime(doc, {calculationLimits}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}
const format = (runtime: ReturnType<typeof load>, ranges: readonly CellRange[], patch: CellFormattingPatch) =>
  runtime.execute({kind: "cells.formatRanges", sheetId: id, ranges, format: patch});
const sheet = (runtime: ReturnType<typeof load>) => runtime.snapshot().document().sheets[id];
const read = (runtime: ReturnType<typeof load>, r: number, c: number) => {
  const saved = sheet(runtime);
  if (r < saved.gridRows && c < saved.gridCols) return runtime.snapshot().authoredFormat(id, {row: r, col: c});
  return resolveAuthoredCellFormat(saved.cells.find(cell => cell.row === r && cell.col === c)?.data.format,
    saved.rowFormats, saved.columnFormats, r, c);
};
const record = (r: number, c: number, format?: object, input = "") => ({row: r, col: c,
  data: {content: {kind: "literal" as const, input, value: input || null}, ...(format === undefined ? {} : {format})}});

it("s4save writes Excel's dominant row runs and five exception records, and repeats unchanged", async () => {
  const runtime = load();
  try {
    expect((await format(runtime, [area(0, 3, 1048575, 16383)], {bgColor: "#FFFF00"})).status).toBe("committed");
    expect((await format(runtime, [row(2)], {bold: true})).status).toBe("committed");
    expect((await format(runtime, [row(2)], {bold: true})).status).toBe("unchanged");
    expect((await format(runtime, [row(6)], {bgColor: "#0000FF"})).status).toBe("committed");
    expect((await format(runtime, [column(5)], {italic: true})).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 3, end: 4, format: {bgColor: "#ffff00"}},
      {start: 5, end: 5, format: {bgColor: "#ffff00", italic: true}}, {start: 6, end: 16383, format: {bgColor: "#ffff00"}}]);
    expect(sheet(runtime).rowFormats).toEqual([{start: 2, end: 2, format: {bgColor: "#ffff00", bold: true}},
      {start: 6, end: 6, format: {bgColor: "#0000ff"}}]);
    expect(sheet(runtime).cells).toEqual([record(2, 0, {bold: true}), record(2, 1, {bold: true}), record(2, 2, {bold: true}),
      record(2, 5, {bold: true, italic: true, bgColor: "#ffff00"}), record(6, 5, {italic: true, bgColor: "#0000ff"})]);
    expect([sheet(runtime).gridRows, sheet(runtime).gridCols]).toEqual([100, 26]);
    expect((await format(runtime, [row(2)], {bold: true})).status).toBe("unchanged");
  } finally {runtime.dispose();}
});

it("A1/p2 and A2 patch row crossings, own formats and the entire column without changing record count", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 4, end: 4, format: {bgColor: "#0000ff"}}];
  doc.sheets[id].cells = [record(2, 2, {bgColor: "#ff0000"})];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [column(2)], {bgColor: "#ffff00"})).status).toBe("committed");
    expect(sheet(runtime).cells).toEqual([record(2, 2, {bgColor: "#ffff00"}), record(4, 2, {bgColor: "#ffff00"})]);
    expect(read(runtime, 4, 3)).toEqual({bgColor: "#0000ff"});
    expect(read(runtime, 5, 2)).toEqual({bgColor: "#ffff00"});
    expect((await format(runtime, [column(2)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).cells).toEqual([record(2, 2, {bgColor: "#ffff00", bold: true}), record(4, 2, {bgColor: "#ffff00", bold: true})]);
    for (const r of [2, 4, 9, 1048575]) expect(read(runtime, r, 2)).toEqual({bgColor: "#ffff00", bold: true});
    expect((await format(runtime, [column(7)], {displayFormat: "0%"})).status).toBe("committed");
    expect(sheet(runtime).cells).toHaveLength(3);
    expect(read(runtime, 4, 7)).toEqual({bgColor: "#0000ff", displayFormat: "0%"});
  } finally {runtime.dispose();}
});

it("B4 whole sheet patches both axes and existing records without materialising a row per worksheet row", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000ff"}}];
  doc.sheets[id].columnFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00"}}];
  doc.sheets[id].cells = [record(1, 3, {bgColor: "#ff0000"})];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [whole], {bgColor: "#00ff00"})).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 0, end: 16383, format: {bgColor: "#00ff00"}}]);
    expect(sheet(runtime).rowFormats).toEqual([{start: 6, end: 6, format: {bgColor: "#00ff00"}}]);
    expect(sheet(runtime).cells).toEqual([record(1, 3, {bgColor: "#00ff00"})]);
    expect(read(runtime, 499, 25)).toEqual({bgColor: "#00ff00"});
  } finally {runtime.dispose();}
});

it("includes orphan default row runs in column intersections", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 4, end: 4, format: {}}];
  doc.sheets[id].columnFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [column(4)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).cells).toEqual([record(4, 4, {bold: true})]);
    expect(read(runtime, 5, 4)).toEqual({bold: true});
  } finally {runtime.dispose();}
});

it("chooses dominance over worksheet width and writes exactly twenty exceptions", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 0, end: 19, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [row(2)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
    expect(sheet(runtime).cells).toHaveLength(20);
    for (let c = 0; c < 20; c++) expect(sheet(runtime).cells.find(cell => cell.col === c)).toEqual(record(2, c, {bgColor: "#ffff00", bold: true}));
    expect(read(runtime, 2, 25)).toEqual({bold: true}); expect(read(runtime, 2, 16383)).toEqual({bold: true});
  } finally {runtime.dispose();}
});

it("materialises all sixty exceptions across a multi-row block with no row run", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 0, end: 19, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [area(2, 0, 4, 16383)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 2, end: 4, format: {bold: true}}]);
    expect(sheet(runtime).cells).toHaveLength(60);
    for (const r of [2, 3, 4]) for (let c = 0; c < 20; c++)
      expect(sheet(runtime).cells.find(cell => cell.row === r && cell.col === c)).toEqual(record(r, c, {bgColor: "#ffff00", bold: true}));
    expect(read(runtime, 4, 19)).toEqual({bgColor: "#ffff00", bold: true});
  } finally {runtime.dispose();}
});

it.each(["crossing colours", "row only"] as const)("whole-sheet deletion removes empty axis coverage with exact undo and redo (%s)", async kind => {
  const doc = document();
  if (kind === "crossing colours") {
    doc.sheets[id].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000ff"}}];
    doc.sheets[id].columnFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00"}}];
  } else doc.sheets[id].rowFormats = [{start: 4, end: 4, format: {bold: true}}];
  const runtime = load(doc);
  try {
    const before = runtime.snapshot().document();
    const outcome = await format(runtime, [whole], kind === "crossing colours" ? {bgColor: null} : {bold: null});
    expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit");
    expect(sheet(runtime)).not.toHaveProperty("rowFormats");
    expect(sheet(runtime)).not.toHaveProperty("columnFormats");
    expect(sheet(runtime).cells).toEqual([]);
    const after = runtime.snapshot().document();
    await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it.each(["column", "row"] as const)("grows for a beyond-grid %s exception with exact undo and redo", async axis => {
  const doc = document();
  if (axis === "column") doc.sheets[id].columnFormats = [{start: 40, end: 40, format: {italic: true}}];
  else doc.sheets[id].rowFormats = [{start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc);
  try {
    const before = runtime.snapshot().document();
    const outcome = await format(runtime, [axis === "column" ? row(2) : column(2)], axis === "column" ? {bold: true} : {italic: true});
    expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit");
    expect(sheet(runtime).cells).toEqual([record(axis === "column" ? 2 : 500, axis === "column" ? 40 : 2, {bold: true, italic: true})]);
    expect([sheet(runtime).gridRows, sheet(runtime).gridCols]).toEqual(axis === "column" ? [100, 41] : [501, 26]);
    const after = runtime.snapshot().document();
    await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("formats value-only and masking records from PRE and skips value-only inheritance against POST", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffff00"}}];
  doc.sheets[id].cells = [record(2, 0, undefined, "x"), record(2, 3, {bgColor: "#ff0000"}), record(2, 4, undefined, "y")];
  doc.results.cells[id] = [{row: 2, col: 0, data: {value: "x"}}, {row: 2, col: 4, data: {value: "y"}}];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [row(2)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).cells).toEqual([record(2, 0, {bold: true}, "x"), record(2, 1, {bold: true}), record(2, 2, {bold: true}),
      record(2, 3, {bgColor: "#ff0000", bold: true}), record(2, 4, undefined, "y")]);
    expect(read(runtime, 2, 4)).toEqual({bgColor: "#ffff00", bold: true});
  } finally {runtime.dispose();}
});

it("uses POST for the no-record skip even when PRE already equals the patched format", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 0, end: 2, format: {bold: true}}, {start: 3, end: 16383, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {
    await format(runtime, [row(2)], {bold: true});
    expect(sheet(runtime).cells).toEqual([record(2, 0, {bold: true}), record(2, 1, {bold: true}), record(2, 2, {bold: true})]);
  } finally {runtime.dispose();}
});

it("settles empty exceptions against POST axes when deleting a property", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffff00", bold: true}}];
  const runtime = load(doc);
  try {
    await format(runtime, [row(2)], {bold: null});
    expect(sheet(runtime).rowFormats).toEqual([{start: 2, end: 2, format: {bgColor: "#ffff00"}}]);
    expect(sheet(runtime).cells).toEqual([record(2, 0, {}), record(2, 1, {}), record(2, 2, {})]);
    expect(read(runtime, 2, 0)).toEqual({});
  } finally {runtime.dispose();}
});

it.each([false, true])("deletes run properties and keeps a default row only with post columns (%s)", async columns => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 2, end: 2, format: {bold: true}}];
  const runtime = load(doc);
  try {
    await format(runtime, [column(2)], {bold: null});
    expect(sheet(runtime).columnFormats).toBeUndefined(); expect(sheet(runtime).cells).toEqual([]);
    await format(runtime, [row(2)], {bold: true});
    if (columns) await format(runtime, [column(2)], {bgColor: "#ffff00"});
    await format(runtime, [row(2)], {bold: null});
    expect(sheet(runtime).rowFormats).toEqual(columns ? [{start: 2, end: 2, format: {}}] : undefined);
  } finally {runtime.dispose();}
});

it("short-circuits an empty whole-row patch without a run or history entry", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {
    const before = runtime.snapshot();
    expect((await format(runtime, [row(2)], {})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before); expect(sheet(runtime).rowFormats).toBeUndefined(); expect(sheet(runtime).cells).toEqual([]);
  } finally {runtime.dispose();}
});

it.each([true, false])("checks whole-axis protection before writes even on empty sheets (formatCells=%s)", async allowed => {
  const doc = document(); doc.sheets[id].protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: allowed}};
  const runtime = load(doc);
  try {
    const before = runtime.snapshot(), outcome = await format(runtime, [column(2)], {bold: true});
    if (allowed) {
      expect(outcome.status).toBe("committed");
      expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
    } else {expect(outcome).toMatchObject({status: "rejected", code: "worksheetProtected"}); expect(runtime.snapshot()).toBe(before);}
    const lockedBefore = runtime.snapshot();
    expect(await format(runtime, [column(2)], {locked: false})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(lockedBefore);
  } finally {runtime.dispose();}
});

it.each(["locked", "hiddenFormula"] as const)("rejects whole-axis %s changes and deletion patches without publishing", async key => {
  const doc = document(); doc.sheets[id].protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const runtime = load(doc);
  try {
    for (const range of [column(2), row(3), whole]) for (const value of [true, false, null]) {
      const before = runtime.snapshot();
      expect(await format(runtime, [range], {[key]: value})).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});

it("formats the merge anchor for a whole row intersecting a merge child", async () => {
  const doc = document(); doc.sheets[id].merges = {"2,1": area(2, 1, 4, 1)};
  const runtime = load(doc), clipped = load(doc);
  try {
    await format(runtime, [row(3)], {bold: true}); await format(clipped, [area(3, 0, 3, 25)], {bold: true});
    expect(sheet(runtime).cells).toEqual([record(2, 1, {bold: true})]);
    expect(read(runtime, 2, 1)).toEqual({bold: true}); expect(read(clipped, 2, 1)).toEqual({bold: true});
  } finally {runtime.dispose(); clipped.dispose();}
});

it("anchors crossing exceptions inside a merge without storing a merge-child record", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 1, end: 1, format: {italic: true}}];
  doc.sheets[id].merges = {"2,1": area(2, 1, 4, 1)};
  const runtime = load(doc);
  try {
    expect((await format(runtime, [row(3)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 3, end: 3, format: {bold: true}}]);
    expect(sheet(runtime).cells).toEqual([record(2, 1, {bold: true, italic: true})]);
    expect(read(runtime, 2, 1)).toEqual({bold: true, italic: true});
  } finally {runtime.dispose();}
});

it("precharges a thousand crossing candidates before cell formatting can charge writes", () => {
  const budget = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxMaterializedCells: 500});
  const resolved = resolveWholeAxisRanges([column(2)], {rows: 100, cols: 26}, budget);
  expect(() => prepareFormatAxisFormats({cells: null, merges: {}, gridRows: 100, gridCols: 26,
    rowFormats: [{start: 0, end: 999, format: {bgColor: "#0000ff"}}]}, resolved, {italic: true}, budget))
    .toThrow(CalculationLimitError);
});

it("precharges row-run crossing rectangles and rejects atomically within a 500-cell budget", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 0, end: 999, format: {bgColor: "#0000ff"}}];
  const runtime = load(doc, {maxMaterializedCells: 500});
  try {
    const before = runtime.snapshot();
    expect(await format(runtime, [column(2)], {italic: true})).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("does not infer whole axes from finite grid coverage", async () => {
  const runtime = load();
  try {
    expect((await format(runtime, [area(0, 2, 99, 2)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toBeUndefined(); expect(sheet(runtime).cells).toHaveLength(100);
    expect(read(runtime, 99, 2)).toEqual({bold: true}); expect(read(runtime, 100, 2)).toBeUndefined();
  } finally {runtime.dispose();}
});

it("materialises whole-row centre-across-selection in-grid and strictly reloads", async () => {
  const runtime = load();
  try {
    await format(runtime, [row(2)], {align: "centerAcrossSelection"});
    expect(sheet(runtime).rowFormats).toBeUndefined(); expect(sheet(runtime).cells).toHaveLength(26);
    expect(read(runtime, 2, 0)).toEqual({align: "centerAcrossSelection"});
    const reloaded = load(runtime.snapshot().document());
    try {expect(reloaded.snapshot().document()).toEqual(runtime.snapshot().document());} finally {reloaded.dispose();}
  } finally {runtime.dispose();}
});

it.each(["tie", "total"] as const)("dominance selector uses leftmost ties and total group width (%s)", async kind => {
  const doc = document(); doc.sheets[id].columnFormats = kind === "tie" ? [
    {start: 0, end: 8191, format: {bgColor: "#ffff00"}}, {start: 8192, end: 16383, format: {bgColor: "#0000ff"}},
  ] : [
    {start: 0, end: 4999, format: {bgColor: "#ffff00"}}, {start: 5000, end: 10999, format: {bgColor: "#0000ff"}},
    {start: 11000, end: 16383, format: {bgColor: "#ffff00"}},
  ];
  const runtime = load(doc);
  try {
    expect((await format(runtime, [row(2)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 2, end: 2, format: {bgColor: "#ffff00", bold: true}}]);
    expect(sheet(runtime).cells).toHaveLength(kind === "tie" ? 8192 : 6000);
    expect(read(runtime, 2, kind === "tie" ? 8192 : 5000)).toEqual({bgColor: "#0000ff", bold: true});
  } finally {runtime.dispose();}
});

it("rejects whole axes geometrically through pivot results and allows an unrelated row", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "7"},
    ]});
    const result = await runtime.execute({kind: "pivot.create", sheetId: id, name: "Axes", anchor: {row: 10, col: 5},
      source: {kind: "range", sheetId: id, range: area(0, 0, 1, 1), fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [],
        measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
    expect(result.status).toBe("committed");
    const before = runtime.snapshot();
    expect(await format(runtime, [column(5)], {bold: true})).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(await format(runtime, [row(10)], {bold: true})).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(await format(runtime, [whole], {bold: true})).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(await format(runtime, [area(10, 5)], {bold: true})).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
    expect((await format(runtime, [row(20)], {bold: true})).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 20, end: 20, format: {bold: true}}]);
  } finally {runtime.dispose();}
});

it.each([11, 42])("sentinel and clipped commands agree at every in-grid cell for seeded fixture %i", async seed => {
  const {mulberry32} = await import("./helpers/differential-sequence");
  const random = mulberry32(seed), doc = document();
  doc.sheets[id].columnFormats = [{start: 0, end: 2, format: {bold: true}},
    {start: 8, end: 28, format: {bgColor: "#ffff00"}}, {start: 40, end: 40, format: {italic: true}}];
  doc.sheets[id].rowFormats = [{start: 3, end: 3, format: {}}, {start: 5, end: 6, format: {bgColor: "#0000ff"}}];
  const used = new Set<string>();
  const cells = [];
  for (let index = 0; index < 12; index++) {
    const r = Math.floor(random() * 9), c = Math.floor(random() * 26), key = `${r},${c}`;
    if (!used.has(key)) {used.add(key); cells.push(record(r, c, index % 3 === 0 ? {} : index % 3 === 1 ? {bgColor: "#ff0000"} : undefined, index % 3 === 2 ? "value" : ""));}
  }
  doc.sheets[id].cells = cells;
  doc.results.cells[id] = cells.filter(cell => cell.data.content.value !== null).map(cell => ({row: cell.row, col: cell.col, data: {value: "value"}}));
  const ranges = [[area(2, 0, 3, 16383)], [area(2, 0, 4, 16383)], [column(2)], [row(2), column(4)], [row(2), area(6, 1, 7, 2)], [whole]];
  const patches: CellFormattingPatch[] = [{bold: true}, {bgColor: "#00ff00"}, {bold: null}, {displayFormat: "0.00"}];
  expect(ranges).toHaveLength(6); expect(patches).toHaveLength(4); expect(cells).toHaveLength(seed === 11 ? 12 : 11);
  for (const rangesForCommand of ranges) for (const patch of patches) {
    const sentinel = load(doc), clipped = load(doc);
    try {
      expect((await format(sentinel, rangesForCommand, patch)).status).toBe("committed");
      const outcome = await format(clipped, rangesForCommand.map(range => area(range.start.row, range.start.col,
        Math.min(99, range.end.row), Math.min(25, range.end.col))), patch);
      expect(["committed", "unchanged"]).toContain(outcome.status);
      for (let r = 0; r < 100; r++) for (let c = 0; c < 26; c++)
        expect(sentinel.snapshot().authoredFormat(id, {row: r, col: c}) ?? {}, `${seed}: ${r},${c}: ${JSON.stringify(rangesForCommand)} ${JSON.stringify(patch)}`)
          .toEqual(clipped.snapshot().authoredFormat(id, {row: r, col: c}) ?? {});
    } finally {sentinel.dispose(); clipped.dispose();}
  }
});

it.each(["tie", "total"] as const)("dominance selector unit returns the leftmost largest total-width group (%s)", async kind => {
  const {prepareFormatAxisFormats} = await import("../features/format-axis-formats");
  const {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} = await import("../model/calculation-limits");
  const columnFormats = kind === "tie" ? [
    {start: 0, end: 8191, format: {bgColor: "#ffff00"}}, {start: 8192, end: 16383, format: {bgColor: "#0000ff"}},
  ] : [
    {start: 0, end: 4999, format: {bgColor: "#ffff00"}}, {start: 5000, end: 10999, format: {bgColor: "#0000ff"}},
    {start: 11000, end: 16383, format: {bgColor: "#ffff00"}},
  ];
  const result = prepareFormatAxisFormats({cells: null, columnFormats, gridRows: 100, gridCols: 26, merges: {}},
    {wholeRows: [{start: 2, end: 2}], wholeColumns: [], wholeSheet: false, partialRanges: [], cellRanges: [area(2, 0, 2, 25)]},
    {bold: true}, createCalculationBudget(DEFAULT_CALCULATION_LIMITS));
  expect(result.columnFormats).toBe(columnFormats);
  expect(result.rowFormats).toEqual([{start: 2, end: 2, format: {bgColor: "#ffff00", bold: true}}]);
  expect(result.candidates).toHaveLength(kind === "tie" ? 8192 : 6000);
  expect(result.candidates[0]).toEqual({row: 2, col: kind === "tie" ? 8192 : 5000});
  expect(result.candidates.at(-1)).toEqual({row: 2, col: kind === "tie" ? 16383 : 10999});
});
