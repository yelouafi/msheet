import {expect, it} from "vitest";
import {isWorksheetOutlineIndexHidden} from "@msheet/core/worksheet-outline";
import {CalculationLimitError, createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument,
  importWorkbookRangeDocument, importWorkbookRangeDocuments, createWorkbookRangeDocumentImportTask, type WorkbookCommand} from "../index";
import {readRangeCopySource} from "../range-copy-source";

const id = "sheet-1", targetId = "sheet-2";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const rows = area(1, 0, 10, 16383), columns = area(0, 1, 1048575, 10), sheetRange = area(0, 0, 1048575, 16383);
const groups = [{id: "outer", start: 2, end: 9, collapsed: false}, {id: "inner", start: 4, end: 6, collapsed: true}];
const outlines = [{start: 2, end: 9, collapsed: false}, {start: 4, end: 6, collapsed: true}];
const json = <T>(value: T): T => JSON.parse(JSON.stringify(value));
async function fixture() {
  const seed = createWorkbookRuntime({rows: 16, cols: 16}, () => {});
  expect((await seed.execute({kind: "sheet.create", name: "Target"})).status).toBe("committed");
  const document = json(seed.snapshot().document()); seed.dispose();
  Object.assign(document.sheets[id], {rowGroups: groups, columnGroups: groups.map(g => ({...g, id: `column-${g.id}`})),
    hiddenRows: {5: true, 10: true}, hiddenColumns: {5: true, 10: true}});
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "recompute"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
function raw() {
  return {axis: "rows", range: area(1, 0, 10, 15), sheet: {id, name: "Sheet1", gridRows: 16, gridCols: 16, cells: [], borderEdges: {}}, axisOutlines: {rows: outlines}};
}
it.each([["rows", rows, {rows: outlines}], ["columns", columns, {columns: outlines}],
  ["sheet", sheetRange, {rows: outlines, columns: outlines}]] as const)("portable %s capture preserves canonical outline families through every importer", async (_axis, range, expected) => {
  const runtime = await fixture();
  try {
    const capture = runtime.snapshot().captureRange(id, range), document = json(exportWorkbookRangeDocument(capture));
    expect(readRangeCopySource(capture).axisOutlines).toEqual(expected);
    expect(document.axisOutlines).toEqual(expected);
    const task = createWorkbookRangeDocumentImportTask(document);
    for (const imported of [importWorkbookRangeDocument(document), task.finish(), ...importWorkbookRangeDocuments([document])])
      expect(readRangeCopySource(imported).axisOutlines).toEqual(expected);
  } finally {runtime.dispose();}
});
it("exports literal outline JSON including an empty rows family", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 3}, () => {});
  try {
    const capture = runtime.snapshot().captureRange(id, area(1, 0, 2, 16383));
    const document = json(exportWorkbookRangeDocument(capture));
    expect(document).toEqual({axis: "rows", axisOutlines: {rows: []}, range: area(1, 0, 2, 2),
      colorContext: {defaultTextColor: {kind: "theme", slot: "dk1"}}, values: [],
      sheet: {id, name: "Sheet1", gridRows: 4, gridCols: 3, cells: [], borderEdges: {}, dataValidationRules: [], conditionalFormats: [],
        columnWidths: {}, rowHeights: {}, hiddenRows: {}}});
    expect(readRangeCopySource(importWorkbookRangeDocument(document)).axisOutlines).toEqual({rows: []});
    expect((await runtime.execute({kind: "outline.create", sheetId: id, axis: "row", start: 1, end: 2, collapsed: true})).status).toBe("committed");
    expect(json(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, area(1, 0, 2, 16383)))))
      .toEqual({...document, axisOutlines: {rows: [{start: 1, end: 2, collapsed: true}]}});
    expect(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, area(0, 0)))).not.toHaveProperty("axisOutlines");
  } finally {runtime.dispose();}
});
it("canonicalizes detached outline order and accepts nesting deeper than seven", () => {
  const document = raw(); document.axisOutlines.rows = json(outlines).reverse();
  const imported = importWorkbookRangeDocument(document);
  document.axisOutlines.rows[0].collapsed = false;
  expect(readRangeCopySource(imported).axisOutlines).toEqual({rows: outlines});
  expect(Object.isFrozen(readRangeCopySource(imported).axisOutlines?.rows)).toBe(true);
  const deep = {...raw(), axisOutlines: {rows: Array.from({length: 8}, (_, i) => ({start: 1, end: 10 - i, collapsed: false}))}};
  expect(readRangeCopySource(importWorkbookRangeDocument(deep)).axisOutlines?.rows).toHaveLength(8);
});
const bad: [string, unknown][] = [
  ["finite", {...raw(), axis: undefined}],
  ["wrong axis", {...raw(), axis: "columns", range: area(0, 0, 15, 10)}],
  ["outside selection", {rows: [{start: 0, end: 2, collapsed: false}]}],
  ["reversed", {rows: [{start: 6, end: 4, collapsed: false}]}],
  ["fraction", {rows: [{start: 2.5, end: 6, collapsed: false}]}],
  ["partial overlap", {rows: [{start: 2, end: 5, collapsed: false}, {start: 4, end: 6, collapsed: false}]}],
  ["identical", {rows: [outlines[0], outlines[0]]}],
  ["extra entry key", {rows: [{...outlines[0], id: "no-id"}]}],
  ["extra family key", {rows: [], extra: []}],
  ["nonboolean", {rows: [{start: 2, end: 6, collapsed: 1}]}],
  ["empty record", {}], ["nonarray", {rows: {}}],
];
it.each(bad)("rejects %s outlines with TypeError in every importer", (_name, value) => {
  const document = _name === "finite" || _name === "wrong axis" ? value : {...raw(), axisOutlines: value};
  expect(() => importWorkbookRangeDocument(document)).toThrow(TypeError);
  expect(() => createWorkbookRangeDocumentImportTask(document).finish()).toThrow(TypeError);
  expect(() => importWorkbookRangeDocuments([document])).toThrow(TypeError);
});
for (const [importer, importDocument] of [
  ["importWorkbookRangeDocument", (document: unknown) => importWorkbookRangeDocument(document)],
  ["createWorkbookRangeDocumentImportTask", (document: unknown) => createWorkbookRangeDocumentImportTask(document).finish()],
  ["importWorkbookRangeDocuments", (document: unknown) => importWorkbookRangeDocuments([document])],
] as const) {
  it.each([
    ["rows", {...raw(), axisOutlines: {rows: [{start: 2, end: 11, collapsed: false}]}}],
    ["columns", {...raw(), axis: "columns", range: area(0, 1, 15, 10), axisOutlines: {columns: [{start: 2, end: 11, collapsed: false}]}}],
  ])(`rejects %s outlines ending beyond the selection but inside the grid through ${importer}`, (_axis, document) => {
    expect(() => importDocument(document)).toThrow(TypeError);
  });
  it.each([
    ["populated", [{start: 2, end: 3, collapsed: false}]],
    ["empty", []],
  ])(`rejects a %s columns outline family on a rows document through ${importer}`, (_population, columns) => {
    expect(() => importDocument({...raw(), axisOutlines: {columns}})).toThrow(TypeError);
  });
}
it("charges outline intervals in the plan and before incremental input copying", () => {
  const document = {...raw(), axisOutlines: {rows: [{start: 1, end: 2, collapsed: false}, {start: 4, end: 5, collapsed: true}, {start: 8, end: 9, collapsed: false}]}};
  expect(() => importWorkbookRangeDocument(document, {maxMaterializedCells: 2})).toThrow(CalculationLimitError);
  expect(() => importWorkbookRangeDocuments([document], {maxMaterializedCells: 3})).toThrow(CalculationLimitError);
  // Invalid cell data would throw TypeError during ownData; the length bound must win before copying it.
  const beforeCopy = {...document, sheet: {...document.sheet, cells: [() => {}]}};
  expect(() => createWorkbookRangeDocumentImportTask(beforeCopy, {maxMaterializedCells: 2})).toThrow(CalculationLimitError);
});
async function commitWithHistory(runtime: Awaited<ReturnType<typeof fixture>>, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
}
function targetState(runtime: Awaited<ReturnType<typeof fixture>>) {
  const sheet = runtime.snapshot().document().sheets[targetId];
  return {...sheet, rowGroups: sheet.rowGroups?.map(({id: _id, ...group}) => group),
    columnGroups: sheet.columnGroups?.map(({id: _id, ...group}) => group)};
}
function hidden(runtime: Awaited<ReturnType<typeof fixture>>, vertical: boolean) {
  const sheet = runtime.snapshot().sheet(targetId), result: number[] = [];
  for (let i = 0; i < 16; i++) if ((vertical ? sheet.hiddenRows : sheet.hiddenColumns)?.[i]
    || isWorksheetOutlineIndexHidden(vertical ? sheet.rowGroups : sheet.columnGroups, i)) result.push(i);
  return result;
}
it.each(["rows", "columns", "sheet"] as const)("G15 portable %s paste matches in-process state, manual hiding and exact history across windows", async axis => {
  const baseline = await fixture(), local = await fixture(), remote = await fixture();
  try {
    const range = axis === "rows" ? rows : axis === "columns" ? columns : sheetRange;
    const source = baseline.snapshot().captureRange(id, range), document = json(exportWorkbookRangeDocument(source));
    const targetStart = axis === "rows" ? {row: 3, col: 0} : axis === "columns" ? {row: 0, col: 3} : {row: 0, col: 0};
    await commitWithHistory(baseline, {kind: "range.paste", source, targetSheetId: targetId, targetStart});
    const localCapture = local.snapshot().captureRange(id, range);
    const localImported = importWorkbookRangeDocument(json(exportWorkbookRangeDocument(localCapture)));
    for (const [runtime, imported] of [[local, localImported], [remote, importWorkbookRangeDocument(document)]] as const) {
      await commitWithHistory(runtime, {kind: "range.paste", source: imported, targetSheetId: targetId, targetStart});
      expect(targetState(runtime)).toEqual(targetState(baseline));
    }
    for (const runtime of [baseline, local, remote]) {
      const target = runtime.snapshot().document().sheets[targetId];
      if (axis !== "columns") {
        expect(target.rowGroups?.map(({id: _id, ...g}) => g)).toEqual(axis === "sheet" ? outlines
          : [{start: 4, end: 11, collapsed: false}, {start: 6, end: 8, collapsed: true}]);
        expect(target.hiddenRows).toEqual(axis === "sheet" ? {5: true, 10: true} : {7: true, 12: true});
        expect(hidden(runtime, true)).toEqual(axis === "sheet" ? [4, 5, 6, 10] : [6, 7, 8, 12]);
      } else {expect(target.rowGroups ?? []).toEqual([]); expect(target.hiddenRows ?? {}).toEqual({});}
      if (axis !== "rows") {
        expect(target.columnGroups?.map(({id: _id, ...g}) => g)).toEqual(axis === "sheet" ? outlines
          : [{start: 4, end: 11, collapsed: false}, {start: 6, end: 8, collapsed: true}]);
        expect(target.hiddenColumns).toEqual(axis === "sheet" ? {5: true, 10: true} : {7: true, 12: true});
        expect(hidden(runtime, false)).toEqual(axis === "sheet" ? [4, 5, 6, 10] : [6, 7, 8, 12]);
      } else {expect(target.columnGroups ?? []).toEqual([]); expect(target.hiddenColumns ?? {}).toEqual({});}
      const sourceIds = ["outer", "inner", "column-outer", "column-inner"];
      for (const group of [...target.rowGroups ?? [], ...target.columnGroups ?? []]) expect(sourceIds).not.toContain(group.id);
      expect([...target.rowGroups ?? [], ...target.columnGroups ?? []]).toHaveLength(axis === "sheet" ? 4 : 2);
      for (const vertical of axis === "sheet" ? [true, false] : [axis === "rows"]) {
        const inner = (vertical ? target.rowGroups : target.columnGroups)![1];
        await commitWithHistory(runtime, {kind: "outline.setCollapsed", sheetId: targetId, axis: vertical ? "row" : "column", groupId: inner.id, collapsed: false});
        expect(hidden(runtime, vertical)).toEqual(axis === "sheet" ? [5, 10] : [7, 12]);
      }
    }
    expect(targetState(local)).toEqual(targetState(baseline)); expect(targetState(remote)).toEqual(targetState(baseline));
  } finally {baseline.dispose(); local.dispose(); remote.dispose();}
});
it("a rows document without outlines clears destination groups, while Paste Special Values ignores imported outlines", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 0, input: "7"}]})).status).toBe("committed");
    const full = json(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, rows)));
    const {axisOutlines: _outlines, ...without} = full;
    const before = runtime.snapshot().document().sheets[id];
    await commitWithHistory(runtime, {kind: "range.pasteSpecial", sources: [importWorkbookRangeDocument(full)], targetSheetId: id,
      targetRange: area(3, 0, 12, 15), options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}});
    expect(runtime.snapshot().document().sheets[id].rowGroups).toEqual(before.rowGroups);
    expect(runtime.snapshot().document().sheets[id].columnGroups).toEqual(before.columnGroups);
    await commitWithHistory(runtime, {kind: "range.paste", source: importWorkbookRangeDocument(without), targetSheetId: id, targetStart: {row: 1, col: 0}});
    expect(runtime.snapshot().document().sheets[id].rowGroups ?? []).toEqual([]);
    expect(runtime.snapshot().document().sheets[id].columnGroups).toEqual(before.columnGroups);
  } finally {runtime.dispose();}
});
it("rejects two imported axis regions at paste without publishing", async () => {
  const runtime = await fixture();
  try {
    const first = raw(), second = {...raw(), range: area(11, 0, 12, 15), axisOutlines: {rows: []}};
    const sources = importWorkbookRangeDocuments([first, second]); expect(sources).toHaveLength(2);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: targetId, targetStart: {row: 0, col: 0}}))
      .toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
