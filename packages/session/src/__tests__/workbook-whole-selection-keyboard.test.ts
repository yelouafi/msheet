import {afterEach, beforeEach, expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {normalizeBounds} from "@msheet/core/bounds";
import {getWorkbookReferencePickReadModel} from "../workbook-reference-pick";
import {createWorkbookSession} from "../workbook-session";
const id = "sheet-1";
let session: ReturnType<typeof createWorkbookSession>;
beforeEach(() => {session = createWorkbookSession({rows: 20, cols: 26}, () => {});});
afterEach(() => session.dispose());

it("S5 extends and shrinks whole columns around the active anchor", async () => {
  await session.selectHeader(id, {kind: "column", index: 2});
  session.navigate("right", true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 3}, whole: "columns"}]);
  session.navigate("left", true); session.navigate("left", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 2}, end: {row: 19, col: 1}, whole: "columns"}]});
  await session.formatSelection({bold: true});
  expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 1, end: 2, format: {bold: true}}]);
});

it("S1 selects the active column without moving C5 and formats its default", async () => {
  await session.selectCell(id, {row: 4, col: 2});
  const before = session.snapshot();
  session.selectEntire("columns");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 2}, ranges: [{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]});
  expect(session.snapshot().selectionFocus).toEqual({row: 4, col: 2, axis: "none"});
  expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().recentGoToTargets).toEqual([]);
  await session.formatSelection({bold: true});
  expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
});

it("S2 maps every area to whole rows in input order", () => {
  session.select(id, {activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 1, col: 1}, end: {row: 2, col: 2}}, {start: {row: 4, col: 4}, end: {row: 4, col: 4}},
  ]});
  session.selectEntire("rows");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 1, col: 0}, end: {row: 2, col: 25}, whole: "rows"},
    {start: {row: 4, col: 0}, end: {row: 4, col: 25}, whole: "rows"},
  ]});
});

it("S3 promotes opposite whole axes to sheet and retains repeated columns", async () => {
  for (const axes of [["rows", "columns"], ["columns", "rows"]] as const) {
    await session.selectCell(id, {row: 4, col: 2});
    session.selectEntire(axes[0]); session.selectEntire(axes[1]);
    expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]});
    session.selectEntire("rows");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]);
  }
  await session.selectCell(id, {row: 4, col: 2});
  session.selectEntire("columns"); session.selectEntire("columns");
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]);
});

it("S4 resolves merged whole columns identically to header selection", async () => {
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 9, col: 2}, end: {row: 9, col: 3}}, mode: "all", coveredContent: "reject"});
  await session.selectCell(id, {row: 4, col: 2}); session.selectEntire("columns");
  const ranges = session.snapshot().selection.ranges;
  expect(ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 3}, whole: "columns"}]);
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(session.snapshot().selection.ranges).toEqual(ranges);
});

it("S6 leaves orthogonal and sheet extends unpublished and extends rows vertically", async () => {
  await session.selectHeader(id, {kind: "column", index: 2});
  const columns = session.snapshot();
  session.navigate("down", true); session.navigate("up", true);
  expect(session.snapshot()).toBe(columns);
  await session.selectHeader(id, {kind: "row", index: 3});
  const rows = session.snapshot(); session.navigate("right", true); session.navigate("left", true);
  expect(session.snapshot()).toBe(rows);
  session.navigate("down", true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 3, col: 0}, end: {row: 4, col: 25}, whole: "rows"}]);
  expect(session.snapshot().selectionFocus).toEqual({row: 4, col: 0, axis: "row"});
  await session.selectHeader(id, {kind: "all"}); const sheet = session.snapshot();
  for (const direction of ["up", "down", "left", "right"] as const) {session.navigate(direction, true); expect(session.snapshot()).toBe(sheet);}
});

it("S7 skips hidden columns while extending whole columns", async () => {
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 3, hidden: true}]});
  await session.selectHeader(id, {kind: "column", index: 2}); session.navigate("right", true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 4}, whole: "columns"}]);
});

it("S8 leaves a whole extend at the grid edge unpublished without growth", async () => {
  await session.selectHeader(id, {kind: "column", index: 25}); const before = session.snapshot();
  session.navigate("right", true);
  expect(session.snapshot()).toBe(before); expect(session.snapshot().workbook.sheet(id).columns).toBe(26);
});

it("S9 remembers the unexpanded focus across merged columns", async () => {
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 0, col: 3}, end: {row: 0, col: 4}}, mode: "all", coveredContent: "reject"});
  await session.selectHeader(id, {kind: "column", index: 2}); session.navigate("right", true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 4}, whole: "columns"}]);
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 3, axis: "column"});
  session.navigate("left", true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]);
});

it("S10 retains earlier finite areas while extending the final whole area", async () => {
  await session.selectCell(id, {row: 4, col: 4});
  await session.selectHeader(id, {kind: "column", index: 6}, false, true); session.navigate("right", true);
  expect(session.snapshot().selection.ranges).toEqual([
    {start: {row: 4, col: 4}, end: {row: 4, col: 4}},
    {start: {row: 0, col: 6}, end: {row: 19, col: 7}, whole: "columns"},
  ]);
});

async function regionData() {
  await session.pasteText("a\tb\nc\td"); await session.selectCell(id, {row: 1, col: 1});
}
it("S11 selects region then sheet without moving B2 or recording Go To/history", async () => {
  await regionData();
  expect(session.goTo("C5")).toEqual({ok: true, sheetId: id, range: {start: {row: 4, col: 2}, end: {row: 4, col: 2}}});
  await session.selectCell(id, {row: 1, col: 1}); const before = session.snapshot();
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});
  expect(session.snapshot().recentGoToTargets).toEqual(["C5"]);
  expect(session.snapshot().history).toBe(before.history); expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]});
  expect(session.snapshot().selectionFocus).toEqual({row: 1, col: 1, axis: "none"});
  expect(session.snapshot().recentGoToTargets).toEqual(["C5"]);
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]});
  for (const axis of ["rows", "columns"] as const) {
    await session.selectCell(id, {row: 1, col: 1}); session.selectEntire(axis);
    expect(session.snapshot().recentGoToTargets).toEqual(["C5"]);
    expect(session.snapshot().history).toBe(before.history);
    expect(session.snapshot().workbook).toBe(before.workbook);
  }
});
it("S12 selects a finite region from a whole column", async () => {
  await regionData(); await session.selectHeader(id, {kind: "column", index: 0});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]);
});
it("S13 selects the sheet immediately from isolated blank or populated cells", async () => {
  await session.selectCell(id, {row: 9, col: 7});
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 9, col: 7}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]});
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 14, col: 9, input: "x"}]});
  await session.selectCell(id, {row: 14, col: 9});
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 14, col: 9}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]});
});
it("S14 preserves snapshots on calculation limits and editing, and validates axes/disposal", () => {
  session.dispose(); session = createWorkbookSession({rows: 20, cols: 26, calculationLimits: {maxCellReads: 1}}, () => {});
  const before = session.snapshot();
  expect(session.selectAll()).toEqual({ok: false, code: "calculationLimit"}); expect(session.snapshot()).toBe(before);
  session.beginEdit("x"); const editing = session.snapshot();
  expect(session.selectAll()).toEqual({ok: false, code: "editing"});
  session.selectEntire("rows"); expect(session.snapshot()).toBe(editing);
  expect(() => session.selectEntire("sheet" as never)).toThrow(RangeError);
  session.dispose(); expect(() => session.selectAll()).toThrow("disposed"); expect(() => session.selectEntire("rows")).toThrow("disposed");
});

it("preserves reversed orientation, duplicate areas and merged whole rows", async () => {
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 2, col: 9}, end: {row: 3, col: 9}}, mode: "all", coveredContent: "reject"});
  session.select(id, {activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 4, col: 4}, end: {row: 2, col: 2}}, {start: {row: 4, col: 4}, end: {row: 2, col: 2}},
  ]});
  session.selectEntire("rows");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 4, col: 0}, end: {row: 2, col: 25}, whole: "rows"},
    {start: {row: 4, col: 0}, end: {row: 2, col: 25}, whole: "rows"},
  ]});
  await session.selectCell(id, {row: 2, col: 1}); session.selectEntire("rows");
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 0}, end: {row: 3, col: 25}, whole: "rows"}]);
  await session.selectHeader(id, {kind: "row", index: 2});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 0}, end: {row: 3, col: 25}, whole: "rows"}]);
});

it("skips hidden, collapsed and filtered rows in both directions with fixed active cell", async () => {
  await session.pasteText("Label\nhide\nkeep\nkeep");
  await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, criteria: {0: {type: "oneOf", values: ["keep"]}}});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 2, hidden: true}]});
  await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 3, end: 4, collapsed: true});
  await session.selectHeader(id, {kind: "row", index: 0}); session.navigate("down", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 5, col: 25}, whole: "rows"}]});
  session.navigate("up", true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 25}, whole: "rows"}]);
  session.navigate("up", true); const before = session.snapshot();
  session.navigate("up", true); expect(session.snapshot()).toBe(before);
  await session.selectHeader(id, {kind: "row", index: 19}); const edge = session.snapshot();
  session.navigate("down", true); expect(session.snapshot()).toBe(edge); expect(session.snapshot().workbook.sheet(id).rows).toBe(20);
});

it("keeps Shift+click finite after a whole selection", async () => {
  await session.selectHeader(id, {kind: "column", index: 2});
  await session.selectCell(id, {row: 4, col: 4}, true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 2}, end: {row: 4, col: 4}}]});
});

it("compares region bounds ignoring orientation and whole intent, requiring one area", async () => {
  await regionData();
  session.select(id, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 0, col: 0}}]});
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]);
  session.select(id, {activeCell: {row: 1, col: 1}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 1, col: 1}, end: {row: 1, col: 1}},
  ]});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]);
});

it("projects keyboard selection during a reference pick", async () => {
  await regionData();
  expect(session.beginReferencePick({targetId: "field", mode: "range", allowMultiple: true, sheetPolicy: "any", ownerSheetId: id})).toBe(true);
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.projection).toEqual({sheetId: id,
    ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}], reference: "A1:B2", value: "A1:B2", cursor: 5});
  session.selectEntire("columns");
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 1}, whole: "columns"}]);
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.projection?.reference).toBe("A1:B20");
});

it("uses region then sheet inside tables and allows locked-cell selection on protected sheets", async () => {
  await regionData();
  expect(await session.createTableFromReference("A1:B2", true)).toEqual({ok: true});
  await session.selectCell(id, {row: 1, col: 1});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]);
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]);
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  await session.selectCell(id, {row: 1, col: 1}); const before = session.snapshot();
  session.selectEntire("rows");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 25}, whole: "rows"}]});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
});

it("S15 extends columns from the last input far edge, preserving the active cell", () => {
  session.select(id, {activeCell: {row: 4, col: 2}, ranges: [{start: {row: 4, col: 2}, end: {row: 4, col: 4}}]});
  session.selectEntire("columns");
  expect(session.snapshot().selectionFocus).toEqual({row: 4, col: 4, axis: "none"});
  session.navigate("right", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 2}, ranges: [
    {start: {row: 0, col: 2}, end: {row: 19, col: 5}, whole: "columns"},
  ]});
});

it("S15 reversed extends columns from the reversed input far edge", () => {
  session.select(id, {activeCell: {row: 4, col: 4}, ranges: [{start: {row: 4, col: 4}, end: {row: 4, col: 2}}]});
  session.selectEntire("columns");
  expect(session.snapshot().selectionFocus).toEqual({row: 4, col: 2, axis: "none"});
  session.navigate("right", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 0, col: 4}, end: {row: 19, col: 3}, whole: "columns"},
  ]});
});

it("S16 extends rows from the last input far edge", () => {
  session.select(id, {activeCell: {row: 4, col: 2}, ranges: [{start: {row: 4, col: 2}, end: {row: 6, col: 2}}]});
  session.selectEntire("rows");
  expect(session.snapshot().selectionFocus).toEqual({row: 6, col: 2, axis: "none"});
  session.navigate("down", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 2}, ranges: [
    {start: {row: 4, col: 0}, end: {row: 7, col: 25}, whole: "rows"},
  ]});
});

it("S17 extends a selected region from the corner opposite active B2", async () => {
  await regionData();
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 0, axis: "none"});
  session.navigate("right", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [
    {start: {row: 1, col: 1}, end: {row: 0, col: 1}},
  ]});
  expect(session.snapshot().selection.ranges.map(normalizeBounds)).toEqual([
    {topLeft: {row: 0, col: 1}, bottomRight: {row: 1, col: 1}},
  ]);
});

it("S17 active A1 extends the region end edges", async () => {
  await regionData(); await session.selectCell(id, {row: 0, col: 0});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selectionFocus).toEqual({row: 1, col: 1, axis: "none"});
  session.navigate("right", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 1, col: 2}},
  ]});
});

it("S17 interior active cell extends the region end edges", async () => {
  await session.pasteText("a\tb\tc\nd\te\tf\ng\th\ti");
  await session.selectCell(id, {row: 1, col: 1});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selectionFocus).toEqual({row: 2, col: 2, axis: "none"});
  session.navigate("right", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [
    {start: {row: 1, col: 1}, end: {row: 2, col: 3}},
  ]});
});

it("S18 expands the Ctrl+A region through merges before selecting the sheet", async () => {
  await session.pasteText("a\tb\nc\td");
  expect((await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 1, col: 1}, end: {row: 1, col: 3}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
  await session.selectCell(id, {row: 1, col: 1});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 1, col: 3}},
  ]});
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 3, axis: "none"});
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"},
  ]});
});

it("S9 transposed remembers the unexpanded focus across merged rows", async () => {
  expect((await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 3, col: 0}, end: {row: 4, col: 0}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
  await session.selectHeader(id, {kind: "row", index: 2}); session.navigate("down", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 0}, ranges: [
    {start: {row: 2, col: 0}, end: {row: 4, col: 25}, whole: "rows"},
  ]});
  expect(session.snapshot().selectionFocus).toEqual({row: 3, col: 0, axis: "row"});
  session.navigate("up", true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 0}, ranges: [
    {start: {row: 2, col: 0}, end: {row: 2, col: 25}, whole: "rows"},
  ]});
  expect(session.snapshot().selectionFocus).toEqual({row: 2, col: 0, axis: "row"});
});

it("S19 selects the active second sheet region and its own whole extent", async () => {
  await regionData();
  expect((await session.createSheet("Second")).status).toBe("committed");
  expect(session.snapshot().workbook.sheets).toHaveLength(2);
  expect((await session.execute({kind: "sheet.ensureGrid", sheetId: "sheet-2", rows: 24, cols: 30})).status).toBe("committed");
  await session.selectCell("sheet-2", {row: 3, col: 3}); await session.pasteText("x\ty\nz\tw");
  await session.selectCell("sheet-2", {row: 4, col: 4});
  expect(session.selectAll()).toEqual({ok: true, target: "region"});
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 3, col: 3}, end: {row: 4, col: 4}},
  ]});
  expect(session.selectAll()).toEqual({ok: true, target: "sheet"});
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 23, col: 29}, whole: "sheet"},
  ]});
});
