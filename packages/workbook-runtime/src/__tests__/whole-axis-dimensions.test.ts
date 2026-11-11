import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument,
  createWorkbookRangeDocumentImportTask, type WorkbookDocument, type WorkbookCommand} from "../index";

const id = "sheet-1", other = "sheet-2";
// Runtime dimensions are pixels: Excel column widths 30/20/5/15 map
// through round(width * 7 + 5) to 215/145/40/110.
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const columns = (first: number, last = first) => area(0, first, 1048575, last);
const rows = (first: number, last = first) => area(first, 0, last, 16383);
const all = area(0, 0, 1048575, 16383);
const empty = {columnWidths: {}, rowHeights: {}, hiddenRows: {}, hiddenColumns: {}};
type Maps = {columnWidths?: Record<number, number>; rowHeights?: Record<number, number>; hiddenRows?: Record<number, boolean>; hiddenColumns?: Record<number, boolean>};
async function fixture(source: Maps = {}, target: Maps = {}) {
  const seed = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await seed.execute({kind: "sheet.create", name: "Sheet2"});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  Object.assign(doc.sheets[id], source); Object.assign(doc.sheets[other], target, {gridRows: 16, gridCols: 16});
  return load(doc);
}
function load(doc: unknown) {
  const result = loadWorkbookRuntime(doc, {resultAgreement: "recompute", formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}
type Runtime = ReturnType<typeof load>;
function maps(runtime: Runtime, sheetId: string) {
  const sheet = runtime.snapshot().document().sheets[sheetId];
  return {columnWidths: sheet.columnWidths, rowHeights: sheet.rowHeights, hiddenRows: sheet.hiddenRows ?? {}, hiddenColumns: sheet.hiddenColumns ?? {}};
}
async function history(runtime: Runtime, command: WorkbookCommand, expectedSource: Maps, expectedTarget?: Maps,
  automaticRows: WorkbookDocument["results"]["automaticRows"] = undefined) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
  expect(maps(runtime, id)).toEqual({...empty, ...expectedSource});
  if (expectedTarget) expect(maps(runtime, other)).toEqual({...empty, ...expectedTarget});
  expect(runtime.snapshot().document().results.automaticRows).toEqual(automaticRows);
  const after = runtime.snapshot().document();
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
}
const paste = (runtime: Runtime, range: ReturnType<typeof area>, row: number, col: number, targetSheetId = id): WorkbookCommand =>
  ({kind: "range.paste", source: runtime.snapshot().captureRange(id, range), targetSheetId, targetStart: {row, col}});
const move = (range: ReturnType<typeof area>, row: number, col: number, targetSheetId = id): WorkbookCommand =>
  ({kind: "range.move", sourceSheetId: id, sourceRange: range, targetSheetId, targetStart: {row, col}});

it.each(["copy", "cut"] as const)("%s preserves stored 12px column widths with exact undo and redo", async kind => {
  const runtime = await fixture({columnWidths: {2: 12, 5: 90}, rowHeights: {2: 2}});
  try {
    await history(runtime, kind === "copy" ? paste(runtime, columns(2), 0, 5) : move(columns(2), 0, 5),
      {columnWidths: kind === "copy" ? {2: 12, 5: 12} : {5: 12}, rowHeights: {2: 2}});
  } finally {runtime.dispose();}
});
it.each(["copy", "cut"] as const)("%s preserves stored 2px row heights with exact undo and redo", async kind => {
  const runtime = await fixture({rowHeights: {2: 2, 6: 40}, columnWidths: {2: 12}});
  try {
    await history(runtime, kind === "copy" ? paste(runtime, rows(2), 6, 0) : move(rows(2), 6, 0),
      {rowHeights: kind === "copy" ? {2: 2, 6: 2} : {6: 2}, columnWidths: {2: 12}});
  } finally {runtime.dispose();}
});

it("X1 empty column copy commits width alone across sheets and preserves target row maps", async () => {
  const runtime = await fixture({columnWidths: {2: 215}, rowHeights: {2: 40}}, {columnWidths: {4: 180}, rowHeights: {7: 55}, hiddenRows: {3: true}});
  try {await history(runtime, paste(runtime, columns(2), 0, 4, other),
    {columnWidths: {2: 215}, rowHeights: {2: 40}}, {columnWidths: {4: 215}, rowHeights: {7: 55}, hiddenRows: {3: true}});} finally {runtime.dispose();}
});
it("X2 copies default, hidden and narrow columns from absolute captured coordinates", async () => {
  const runtime = await fixture({columnWidths: {2: 215, 3: 40, 5: 99}, hiddenColumns: {2: true, 5: true}, rowHeights: {3: 40}});
  try {await history(runtime, paste(runtime, columns(1, 3), 0, 5),
    {columnWidths: {2: 215, 3: 40, 6: 215, 7: 40}, hiddenColumns: {2: true, 6: true}, rowHeights: {3: 40}});} finally {runtime.dispose();}
});
it("X3 empty default columns reset destination size and visibility and commit", async () => {
  const runtime = await fixture({columnWidths: {4: 180}, hiddenColumns: {5: true}});
  try {await history(runtime, paste(runtime, columns(2, 3), 0, 4), {});} finally {runtime.dispose();}
});
it("X4 row copy carries manual height only and preserves target column maps", async () => {
  const runtime = await fixture({rowHeights: {2: 40}, hiddenRows: {3: true}, columnWidths: {2: 215}},
    {columnWidths: {2: 99}, hiddenColumns: {5: true}, rowHeights: {7: 72}});
  try {await history(runtime, paste(runtime, rows(2), 7, 0, other),
    {rowHeights: {2: 40}, hiddenRows: {3: true}, columnWidths: {2: 215}},
    {columnWidths: {2: 99}, hiddenColumns: {5: true}, rowHeights: {7: 40}});} finally {runtime.dispose();}
});
it("X5 sheet copy replaces all four sparse maps including target overrides beyond the source grid", async () => {
  const runtime = await fixture({columnWidths: {2: 215}, rowHeights: {4: 40}, hiddenRows: {4: true}, hiddenColumns: {2: true}},
    {columnWidths: {1: 90, 14: 99}, rowHeights: {1: 60, 14: 70}, hiddenRows: {1: true, 14: true}, hiddenColumns: {1: true, 14: true}});
  try {await history(runtime, paste(runtime, all, 0, 0, other),
    {columnWidths: {2: 215}, rowHeights: {4: 40}, hiddenRows: {4: true}, hiddenColumns: {2: true}},
    {columnWidths: {2: 215}, rowHeights: {4: 40}, hiddenRows: {4: true}, hiddenColumns: {2: true}});} finally {runtime.dispose();}
});
it("X6 finite copy C1:C5 leaves all dimension and visibility maps unchanged", async () => {
  const runtime = await fixture({columnWidths: {2: 215, 4: 99}, rowHeights: {2: 40}, hiddenRows: {2: true}, hiddenColumns: {2: true}});
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "finite"}]});
    await history(runtime, paste(runtime, area(0, 2, 4, 2), 0, 4),
      {columnWidths: {2: 215, 4: 99}, rowHeights: {2: 40}, hiddenRows: {2: true}, hiddenColumns: {2: true}});
  } finally {runtime.dispose();}
});
it("M1 cut column transfers width and resets vacated source", async () => {
  const runtime = await fixture({columnWidths: {2: 215}, rowHeights: {2: 40}, hiddenRows: {4: true}});
  try {await history(runtime, move(columns(2), 0, 5), {columnWidths: {5: 215}, rowHeights: {2: 40}, hiddenRows: {4: true}});} finally {runtime.dispose();}
});
it("M2 cut hidden column keeps its underlying width and resets source visibility", async () => {
  const runtime = await fixture({columnWidths: {2: 215, 3: 145}, hiddenColumns: {2: true}});
  try {await history(runtime, move(columns(2, 3), 0, 5), {columnWidths: {5: 215, 6: 145}, hiddenColumns: {5: true}});} finally {runtime.dispose();}
});
it("M3 overlap uses PRE widths so F15 is replaced by E5", async () => {
  const runtime = await fixture({columnWidths: {2: 215, 3: 145, 4: 40, 5: 110}});
  try {await history(runtime, move(columns(2, 4), 0, 3), {columnWidths: {3: 215, 4: 145, 5: 40}});} finally {runtime.dispose();}
});
it("M4 cross-sheet cut row resets source and transfers hidden manual height", async () => {
  const runtime = await fixture({rowHeights: {2: 40}, hiddenRows: {2: true}, columnWidths: {2: 215}},
    {columnWidths: {2: 99}, hiddenColumns: {5: true}});
  try {await history(runtime, move(rows(2), 7, 0, other), {columnWidths: {2: 215}},
    {rowHeights: {7: 40}, hiddenRows: {7: true}, columnWidths: {2: 99}, hiddenColumns: {5: true}});} finally {runtime.dispose();}
});
it("sheet cut into a larger target clips source resets to its own grid", async () => {
  const runtime = await fixture({columnWidths: {2: 215}, rowHeights: {4: 40}, hiddenRows: {4: true}, hiddenColumns: {2: true}},
    {columnWidths: {14: 99}, rowHeights: {14: 70}, hiddenRows: {14: true}, hiddenColumns: {14: true}});
  try {await history(runtime, move(all, 0, 0, other), {},
    {columnWidths: {2: 215}, rowHeights: {4: 40}, hiddenRows: {4: true}, hiddenColumns: {2: true}});} finally {runtime.dispose();}
});
it("sheet cut resets source-edge metadata without growing a smaller source grid", async () => {
  const runtime = await fixture({columnWidths: {9: 12}, rowHeights: {9: 2}, hiddenRows: {9: true}, hiddenColumns: {9: true}},
    {columnWidths: {15: 99}, rowHeights: {15: 70}, hiddenRows: {15: true}, hiddenColumns: {15: true}});
  try {
    await history(runtime, move(all, 0, 0, other), {},
      {columnWidths: {9: 12}, rowHeights: {9: 2}, hiddenRows: {9: true}, hiddenColumns: {9: true}});
    const sheets = runtime.snapshot().document().sheets;
    expect([sheets[id].gridRows, sheets[id].gridCols]).toEqual([10, 10]);
    expect([sheets[other].gridRows, sheets[other].gridCols]).toEqual([16, 16]);
  } finally {runtime.dispose();}
});
it("stale self capture restores the captured width while a fresh self paste stays unchanged", async () => {
  const runtime = await fixture({columnWidths: {2: 215}});
  try {
    const command = paste(runtime, columns(2), 0, 2), before = runtime.snapshot();
    expect((await runtime.execute(command)).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before);
    await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 145}]});
    await history(runtime, command, {columnWidths: {2: 215}});
  } finally {runtime.dispose();}
});

it.each(["copy", "cut"] as const)("%s row visibility recalculates SUBTOTAL even when C8 stays 5", async kind => {
  const runtime = await fixture({hiddenRows: {2: true}});
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 2, col: 0, input: "x"}, {row: 7, col: 0, input: "y"}, {row: 2, col: 2, input: "5"}, {row: 7, col: 2, input: "5"},
      {row: 0, col: 1, input: kind === "copy" ? "=SUBTOTAL(109,C1:C10)" : "=SUBTOTAL(109,C5:C10)"}]});
    expect(runtime.snapshot().cell(id, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
    await history(runtime, kind === "copy" ? paste(runtime, rows(2), 7, 0) : move(rows(2), 7, 0),
      {hiddenRows: kind === "copy" ? {2: true, 7: true} : {7: true}});
    expect(runtime.snapshot().cell(id, {row: 0, col: 1})?.input).toBe(kind === "copy" ? "=SUBTOTAL(109,C1:C10)" : "=SUBTOTAL(109,C5:C10)");
    expect(runtime.snapshot().cell(id, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0});
  } finally {runtime.dispose();}
});

it.each(["copy", "cut"] as const)("%s column metadata uses the grown destination grid", async kind => {
  const runtime = await fixture({columnWidths: {2: 215}, hiddenColumns: {2: true}, rowHeights: {4: 40}});
  try {
    await history(runtime, kind === "copy" ? paste(runtime, columns(2), 0, 20) : move(columns(2), 0, 20),
      {columnWidths: kind === "copy" ? {2: 215, 20: 215} : {20: 215},
        hiddenColumns: kind === "copy" ? {2: true, 20: true} : {20: true}, rowHeights: {4: 40}});
    expect(runtime.snapshot().document().sheets[id].gridCols).toBe(21);
  } finally {runtime.dispose();}
});

it.each(["copy", "cut"] as const)("%s row metadata uses the grown destination grid", async kind => {
  const runtime = await fixture({rowHeights: {2: 40}, hiddenRows: {2: true}, columnWidths: {4: 99}});
  try {
    await history(runtime, kind === "copy" ? paste(runtime, rows(2), 20, 0) : move(rows(2), 20, 0),
      {rowHeights: kind === "copy" ? {2: 40, 20: 40} : {20: 40},
        hiddenRows: kind === "copy" ? {2: true, 20: true} : {20: true}, columnWidths: {4: 99}});
    expect(runtime.snapshot().document().sheets[id].gridRows).toBe(21);
  } finally {runtime.dispose();}
});

it.each([
  ["columns", "sync"], ["columns", "task"], ["rows", "sync"], ["rows", "task"],
] as const)("portable %s capture round trips dimensions and hidden flags through %s decoder", async (axis, decoder) => {
  const runtime = await fixture({columnWidths: {2: 215}, hiddenColumns: {2: true}, rowHeights: {2: 40}, hiddenRows: {2: true}});
  try {
    const exported = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, axis === "columns" ? columns(2) : rows(2)))));
    const source = decoder === "sync" ? importWorkbookRangeDocument(exported) : createWorkbookRangeDocumentImportTask(exported).finish();
      await history(runtime, {kind: "range.paste", source, targetSheetId: other, targetStart: axis === "columns" ? {row: 0, col: 5} : {row: 7, col: 0}},
        {columnWidths: {2: 215}, hiddenColumns: {2: true}, rowHeights: {2: 40}, hiddenRows: {2: true}},
        axis === "columns" ? {columnWidths: {5: 215}, hiddenColumns: {5: true}} : {rowHeights: {7: 40}, hiddenRows: {7: true}});

  } finally {runtime.dispose();}
});
it("range document decoders reject finite axis maps and out-of-interval keys", async () => {
  const runtime = await fixture();
  try {
    const finite = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, area(0, 2, 4, 2)));
    const column = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, columns(2)));
    const row = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, rows(2)));
    const invalid = [
      ...["rowHeights", "hiddenRows", "hiddenColumns"].map(field => ({...finite, sheet: {...finite.sheet, [field]: {}}})),
      {...column, sheet: {...column.sheet, hiddenColumns: {3: true}}},
      {...row, sheet: {...row.sheet, rowHeights: {3: 40}}}, {...row, sheet: {...row.sheet, hiddenRows: {3: true}}},
      {...column, sheet: {...column.sheet, hiddenRows: {2: true}}}, {...row, sheet: {...row.sheet, hiddenColumns: {2: true}}},
    ];
    expect(invalid).toHaveLength(8);
    for (const document of invalid) {
      expect(() => importWorkbookRangeDocument(document)).toThrow(TypeError);
      expect(() => createWorkbookRangeDocumentImportTask(document).finish()).toThrow(TypeError);
    }
  } finally {runtime.dispose();}
});

it.each(["copy", "cut"] as const)("%s rejects hiding the last visible column atomically", async kind => {
  const runtime = await fixture({hiddenColumns: {2: true}}, {hiddenColumns: {0: true, 1: true, 2: true, 3: true, 4: true, 5: true, 6: true, 7: true, 8: true, 9: true, 10: true, 11: true, 12: true, 13: true, 14: true}});
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute(kind === "copy" ? paste(runtime, columns(2), 0, 15, other) : move(columns(2), 0, 15, other)))
      .toMatchObject({status: "rejected", code: "lastVisibleAxisEntry"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each([
  ["copy", 40], ["copy", null], ["cut", 40], ["cut", null],
] as const)("%s automatic source captures baseSize %s and drops written row provenance", async (kind, baseSize) => {
  const runtime = await fixture({columnWidths: {2: 215}}, {columnWidths: {2: 99}});
  const detach = runtime.attachRowHeightResolver(() => ({updates: [
    {sheetId: id, writes: [{index: 2, size: 72}, {index: 9, size: 80}]},
    {sheetId: other, writes: [{index: 7, size: 88}]},
  ], automaticRows: [
    {sheetId: id, row: 2, size: 72, baseSize}, {sheetId: id, row: 9, size: 80, baseSize: null},
    {sheetId: other, row: 7, size: 88, baseSize: null},
  ]}));
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 0, input: "text"}]})).status).toBe("committed");
    detach();
    expect(runtime.snapshot().document().results.automaticRows).toHaveLength(3);
    await history(runtime, kind === "copy" ? paste(runtime, rows(2), 7, 0, other) : move(rows(2), 7, 0, other),
      {columnWidths: {2: 215}, rowHeights: kind === "copy" ? {2: 72, 9: 80} : {9: 80}},
      {columnWidths: {2: 99}, rowHeights: baseSize === null ? {} : {7: 40}},
      kind === "copy" ? [{sheetId: id, row: 2, size: 72, baseSize}, {sheetId: id, row: 9, size: 80, baseSize: null}]
        : [{sheetId: id, row: 9, size: 80, baseSize: null}]);
    const reloaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status === "loaded") {expect(reloaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document()); reloaded.runtime.dispose();}
  } finally {detach(); runtime.dispose();}
});

it.each(["copy", "cut"] as const)("%s default empty row resets destination height and drops automatic provenance", async kind => {
  const runtime = await fixture({rowHeights: {9: 50}}, {columnWidths: {2: 99}});
  const detach = runtime.attachRowHeightResolver(() => ({updates: [{sheetId: other, writes: [{index: 7, size: 88}]}],
    automaticRows: [{sheetId: other, row: 7, size: 88, baseSize: 40}]}));
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 9, col: 0, input: "trigger"}]})).status).toBe("committed");
    detach();
    expect(runtime.snapshot().document().results.automaticRows).toEqual([{sheetId: other, row: 7, size: 88, baseSize: 40}]);
    await history(runtime, kind === "copy" ? paste(runtime, rows(2), 7, 0, other) : move(rows(2), 7, 0, other),
      {rowHeights: {9: 50}}, {columnWidths: {2: 99}}, undefined);
    const reloaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status === "loaded") {expect(reloaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document()); reloaded.runtime.dispose();}
  } finally {detach(); runtime.dispose();}
});

it("sheet paste rejects the last visible row using POST filter results atomically", async () => {
  const seed = createWorkbookRuntime({rows: 3, cols: 3}, () => {});
  await seed.execute({kind: "sheet.create", name: "Sheet2"});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  Object.assign(doc.sheets[id], {gridRows: 3, gridCols: 3, hiddenRows: {0: true, 2: true}});
  Object.assign(doc.sheets[other], {gridRows: 3, gridCols: 3});
  const runtime = load(doc);
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "Drop"}, {row: 2, col: 0, input: "Drop"}]});
    await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 1, col: 0, input: "Keep"}, {row: 2, col: 0, input: "Drop"}]});
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: other}, range: area(0, 0, 2, 0), criteria: {0: {type: "equals", value: "Keep"}}});
    expect(runtime.snapshot().sheet(other).filteredRows).toEqual({2: true});
    const before = runtime.snapshot(), published: unknown[] = [];
    const unsubscribe = runtime.subscribe(() => published.push(runtime.snapshot()));
    expect(await runtime.execute(paste(runtime, all, 0, 0, other)))
      .toEqual({status: "rejected", code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."});
    expect(runtime.snapshot()).toBe(before);
    expect(published).toEqual([]);
    unsubscribe();
  } finally {runtime.dispose();}
});

it("sheet paste commits when POST filter results reveal the remaining row", async () => {
  const seed = createWorkbookRuntime({rows: 3, cols: 3}, () => {});
  await seed.execute({kind: "sheet.create", name: "Sheet2"});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  Object.assign(doc.sheets[id], {gridRows: 3, gridCols: 3, hiddenRows: {0: true, 2: true}});
  Object.assign(doc.sheets[other], {gridRows: 3, gridCols: 3});
  const runtime = load(doc);
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "Keep"}, {row: 2, col: 0, input: "Drop"}]});
    await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 1, col: 0, input: "Drop"}, {row: 2, col: 0, input: "Keep"}]});
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: other}, range: area(0, 0, 2, 0), criteria: {0: {type: "equals", value: "Keep"}}});
    expect(runtime.snapshot().sheet(other).filteredRows).toEqual({1: true});
    await history(runtime, paste(runtime, all, 0, 0, other),
      {hiddenRows: {0: true, 2: true}}, {hiddenRows: {0: true, 2: true}});
    expect(runtime.snapshot().sheet(other).filteredRows).toEqual({2: true});
    expect(runtime.snapshot().cell(other, {row: 1, col: 0})?.value).toBe("Keep");
  } finally {runtime.dispose();}
});

it("empty manual row paste commits an automatic-provenance-only change with exact history and native reload", async () => {
  const runtime = await fixture({rowHeights: {2: 88}}, {rowHeights: {7: 40}});
  const detach = runtime.attachRowHeightResolver(() => ({updates: [{sheetId: other, writes: [{index: 7, size: 88}]}],
    automaticRows: [{sheetId: other, row: 7, size: 88, baseSize: 40}]}));
  try {
    await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 9, col: 0, input: "trigger"}]});
    detach();
    expect(runtime.snapshot().cell(id, {row: 2, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(other, {row: 7, col: 0})).toBeUndefined();
    expect(runtime.snapshot().document().results.automaticRows).toEqual([{sheetId: other, row: 7, size: 88, baseSize: 40}]);
    await history(runtime, paste(runtime, rows(2), 7, 0, other), {rowHeights: {2: 88}}, {rowHeights: {7: 88}}, undefined);
    const reloaded = load(runtime.snapshot().document());
    try {expect(reloaded.snapshot().document()).toEqual(runtime.snapshot().document());} finally {reloaded.dispose();}
  } finally {detach(); runtime.dispose();}
});

it.each(["copy", "cut"] as const)("%s column transfer preserves source and target automatic rows with exact history and native reload", async kind => {
  const runtime = await fixture({columnWidths: {2: 215}, rowHeights: {2: 40}}, {rowHeights: {7: 50}});
  const detach = runtime.attachRowHeightResolver(() => ({updates: [
    {sheetId: id, writes: [{index: 2, size: 72}]}, {sheetId: other, writes: [{index: 7, size: 88}]},
  ], automaticRows: [{sheetId: id, row: 2, size: 72, baseSize: 40}, {sheetId: other, row: 7, size: 88, baseSize: 50}]}));
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 2, input: "text"}]});
    detach();
    expect(runtime.snapshot().document().results.automaticRows).toEqual([
      {sheetId: id, row: 2, size: 72, baseSize: 40}, {sheetId: other, row: 7, size: 88, baseSize: 50}]);
    await history(runtime, kind === "copy" ? paste(runtime, columns(2), 0, 5, other) : move(columns(2), 0, 5, other),
      {columnWidths: kind === "copy" ? {2: 215} : {}, rowHeights: {2: 72}}, {columnWidths: {5: 215}, rowHeights: {7: 88}},
      [{sheetId: id, row: 2, size: 72, baseSize: 40}, {sheetId: other, row: 7, size: 88, baseSize: 50}]);
    expect(runtime.snapshot().cell(other, {row: 2, col: 5})?.value).toBe("text");
    const reloaded = load(runtime.snapshot().document());
    try {expect(reloaded.snapshot().document()).toEqual(runtime.snapshot().document());} finally {reloaded.dispose();}
  } finally {detach(); runtime.dispose();}
});

it("row cut within a filter body rejects the last visible row after vacated source filtering", async () => {
  const seed = createWorkbookRuntime({rows: 3, cols: 3}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  doc.sheets[id].hiddenRows = {0: true, 2: true};
  const runtime = load(doc);
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "Keep"}, {row: 1, col: 0, input: "Keep"}, {row: 2, col: 0, input: "Drop"}]});
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 2, 2),
      hasHeaders: false, criteria: {0: {type: "equals", value: "Keep"}}});
    expect(runtime.snapshot().sheet(id).filteredRows).toEqual({2: true});
    const before = runtime.snapshot(), published: unknown[] = [];
    const unsubscribe = runtime.subscribe(() => published.push(runtime.snapshot()));
    expect(await runtime.execute(move(rows(0), 1, 0)))
      .toEqual({status: "rejected", code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."});
    expect(runtime.snapshot()).toBe(before);
    expect(published).toEqual([]);
    unsubscribe();
  } finally {runtime.dispose();}
});
