import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {isWorksheetOutlineIndexHidden} from "@msheet/core/worksheet-outline";
import type {WorksheetOutlineGroup} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, type WorkbookCommand} from "../index";
import {createEmptyWorkbook} from "../model/create-workbook";
import {captureAxisOutlines, createOutlineTransferAllocator, prepareWholeAxisOutlines} from "../features/whole-axis-outlines";
import {decodeDocumentOutline} from "../features/document-outline";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";

const id = "sheet-1", other = "sheet-2";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const rows = (first: number, last = first) => area(first, 0, last, 16383);
const columns = (first: number, last = first) => area(0, first, 1048575, last);
const all = area(0, 0, 1048575, 16383);
const g = (id: string, start: number, end: number, collapsed = false): WorksheetOutlineGroup => ({id, start, end, collapsed});
type Outlines = {rowGroups?: WorksheetOutlineGroup[]; columnGroups?: WorksheetOutlineGroup[]; hiddenRows?: Record<number, boolean>; hiddenColumns?: Record<number, boolean>};
async function fixture(source: Outlines = {}, target: Outlines = {}, count = 40, targetCount = count) {
  const seed = createWorkbookRuntime({rows: count, cols: count, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await seed.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  Object.assign(doc.sheets[id], source); Object.assign(doc.sheets[other], target, {gridRows: targetCount, gridCols: targetCount});
  const loaded = loadWorkbookRuntime(doc, {resultAgreement: "recompute", formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
type Runtime = Awaited<ReturnType<typeof fixture>>;
const paste = (runtime: Runtime, range: ReturnType<typeof area>, row: number, col = 0, targetSheetId = id): WorkbookCommand =>
  ({kind: "range.paste", source: runtime.snapshot().captureRange(id, range), targetSheetId, targetStart: {row, col}});
const move = (range: ReturnType<typeof area>, row: number, col = 0, targetSheetId = id): WorkbookCommand =>
  ({kind: "range.move", sourceSheetId: id, sourceRange: range, targetSheetId, targetStart: {row, col}});
function assertOutlines(runtime: Runtime, sheetId: string, expected: Outlines, hidden: number[], vertical = true) {
  const sheet = runtime.snapshot().document().sheets[sheetId];
  expect(sheet.rowGroups ?? []).toEqual(expected.rowGroups ?? []);
  expect(sheet.columnGroups ?? []).toEqual(expected.columnGroups ?? []);
  expect(sheet.hiddenRows ?? {}).toEqual(expected.hiddenRows ?? {});
  expect(sheet.hiddenColumns ?? {}).toEqual(expected.hiddenColumns ?? {});
  const actual: number[] = [];
  for (let lane = 0; lane < (vertical ? sheet.gridRows : sheet.gridCols); lane++) {
    if ((vertical ? sheet.hiddenRows : sheet.hiddenColumns)?.[lane]
      || isWorksheetOutlineIndexHidden(vertical ? sheet.rowGroups : sheet.columnGroups, lane)) actual.push(lane);
  }
  expect(actual).toEqual(hidden);
}
async function history(runtime: Runtime, command: WorkbookCommand, check: () => void) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  check(); const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
  return result.commit.history;
}
// All coordinates are zero-based. Excel rows 11:12 = {start:10,end:11}.
it("G1 O1 row copy carries a collapsed group with a fresh id and exact history", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)]});
  try {await history(runtime, paste(runtime, rows(1, 4), 9), () => assertOutlines(runtime, id,
    {rowGroups: [g("source", 2, 3, true), g("outline-1", 10, 11, true)]}, [2, 3, 10, 11]));} finally {runtime.dispose();}
});
it("G2 P1 row cut resets vacated outlines and visibility", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)], hiddenRows: {1: true}});
  try {await history(runtime, move(rows(1, 4), 9), () => assertOutlines(runtime, id,
    {rowGroups: [g("outline-1", 10, 11, true)], hiddenRows: {9: true}}, [9, 10, 11]));} finally {runtime.dispose();}
});
it("G3 P2 column copy transfers I:J and leaves row groups alone", async () => {
  const runtime = await fixture({rowGroups: [g("rows", 1, 2)], columnGroups: [g("source", 3, 4, true)]});
  try {await history(runtime, paste(runtime, columns(2, 5), 0, 7), () => assertOutlines(runtime, id,
    {rowGroups: [g("rows", 1, 2)], columnGroups: [g("source", 3, 4, true), g("outline-1", 8, 9, true)]}, [3, 4, 8, 9], false));} finally {runtime.dispose();}
});
const cases: {name: string; groups: WorksheetOutlineGroup[]; from: [number, number]; to: number; expected: WorksheetOutlineGroup[]; hidden: number[]}[] = [
  {name: "G4 P3 splits expanded 1:20 around plain rows 10:13", groups: [g("source", 0, 19)], from: [29, 32], to: 9,
    expected: [g("outline-1", 0, 8), g("outline-2", 13, 19)], hidden: []},
  {name: "G5 P4 merges matching expanded lanes into 1:13", groups: [g("target", 0, 8), g("source", 29, 32)], from: [29, 32], to: 9,
    expected: [g("outline-1", 0, 12), g("source", 29, 32)], hidden: []},
  {name: "G6 P5 clips collapsed rows 3:6 to rows 20:21", groups: [g("source", 2, 5, true)], from: [4, 7], to: 19,
    expected: [g("source", 2, 5, true), g("outline-1", 19, 20, true)], hidden: [2, 3, 4, 5, 19, 20]},
  {name: "G7 P6 carries nested depth and collapse", groups: [g("outer", 2, 7), g("inner", 3, 4, true)], from: [1, 8], to: 19,
    expected: [g("outer", 2, 7), g("inner", 3, 4, true), g("outline-1", 20, 25), g("outline-2", 21, 22, true)], hidden: [3, 4, 21, 22]},
  {name: "G8 P7 plain rows remove collapsed destination", groups: [g("target", 9, 12, true)], from: [29, 32], to: 9,
    expected: [], hidden: []},
  {name: "G9 keeps adjacent mixed collapse states separate without manual hiding", groups: [g("target", 0, 8, true), g("source", 29, 32)], from: [29, 32], to: 9,
    expected: [g("target", 0, 8, true), g("outline-1", 9, 12), g("source", 29, 32)], hidden: [0, 1, 2, 3, 4, 5, 6, 7, 8]},
  {name: "G10 merges identical clipped intervals into one group", groups: [g("outer", 0, 9), g("inner", 4, 9)], from: [4, 7], to: 19,
    expected: [g("outer", 0, 9), g("inner", 4, 9), g("outline-1", 19, 22)], hidden: []},
  {name: "G10b identical clipped intervals OR their collapsed flags", groups: [g("outer", 0, 9), g("inner", 4, 9, true)], from: [4, 7], to: 19,
    expected: [g("outer", 0, 9), g("inner", 4, 9, true), g("outline-1", 19, 22, true)], hidden: [4, 5, 6, 7, 8, 9, 19, 20, 21, 22]},
  {name: "G16 retained adjacent child groups keep ids and flags while parent splits", groups: [g("A", 0, 19), g("B", 2, 4, true), g("C", 5, 7)], from: [29, 30], to: 14,
    expected: [g("outline-1", 0, 13), g("B", 2, 4, true), g("C", 5, 7), g("outline-2", 16, 19)], hidden: [2, 3, 4]},
  {name: "G17 overlap copy uses PRE groups and splits row 3 from rows 5:6", groups: [g("source", 2, 3, true)], from: [1, 4], to: 3,
    expected: [g("outline-1", 2, 2, true), g("outline-2", 4, 5, true)], hidden: [2, 4, 5]},
];
for (const c of cases) it(c.name, async () => {
  const runtime = await fixture({rowGroups: c.groups});
  try {await history(runtime, paste(runtime, rows(...c.from), c.to), () => assertOutlines(runtime, id, {rowGroups: c.expected}, c.hidden));} finally {runtime.dispose();}
});
it("A1 parent joins bound child joins across a copy boundary", async () => {
  const runtime = await fixture({rowGroups: [g("C", 20, 23, true), g("D", 20, 21)]},
    {rowGroups: [g("A", 0, 9), g("B", 5, 9)]});
  try {await history(runtime, paste(runtime, rows(20, 23), 10, 0, other), () => {
    assertOutlines(runtime, id, {rowGroups: [g("C", 20, 23, true), g("D", 20, 21)]}, [20, 21, 22, 23]);
    assertOutlines(runtime, other, {rowGroups: [g("A", 0, 9), g("B", 5, 9),
      g("outline-1", 10, 13, true), g("outline-2", 10, 11)]}, [10, 11, 12, 13]);
  });} finally {runtime.dispose();}
});
it.each(["rows", "columns"] as const)("G8 %s removal deletes the outline field and history restores it exactly", async axis => {
  const vertical = axis === "rows", field = vertical ? "rowGroups" : "columnGroups";
  for (const kind of ["copy", "cut"] as const) {
    const runtime = await fixture({[field]: [g("target", 9, 12, true)]});
    try {
      expect(runtime.snapshot().document().sheets[id][field]).toEqual([g("target", 9, 12, true)]);
      const range = vertical ? rows(29, 32) : columns(29, 32);
      await history(runtime, kind === "copy" ? paste(runtime, range, vertical ? 9 : 0, vertical ? 0 : 9)
        : move(range, vertical ? 9 : 0, vertical ? 0 : 9), () => {
        expect(runtime.snapshot().document().sheets[id]).not.toHaveProperty(field);
        assertOutlines(runtime, id, {}, [], vertical);
      });
    } finally {runtime.dispose();}
  }
});
it.each(["rows", "columns"] as const)("cross-sheet %s cut deletes the vacated outline field with exact history", async axis => {
  const vertical = axis === "rows", field = vertical ? "rowGroups" : "columnGroups";
  const runtime = await fixture({[field]: [g("source", 2, 3, true)]});
  try {await history(runtime, move(vertical ? rows(1, 4) : columns(1, 4), vertical ? 9 : 0, vertical ? 0 : 9, other), () => {
    expect(runtime.snapshot().document().sheets[id]).not.toHaveProperty(field);
    assertOutlines(runtime, id, {}, [], vertical);
    assertOutlines(runtime, other, {[field]: [g("outline-1", 10, 11, true)]}, [10, 11], vertical);
  });} finally {runtime.dispose();}
});
it("2f absent outline fields stay absent after a plain select-all paste", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "plain"}]})).status).toBe("committed");
    await history(runtime, paste(runtime, all, 0, 0, other), () => {
      const sheet = runtime.snapshot().document().sheets[other];
      expect(sheet).not.toHaveProperty("rowGroups"); expect(sheet).not.toHaveProperty("columnGroups");
      expect(runtime.snapshot().cell(other, {row: 0, col: 0})?.input).toBe("plain");
      assertOutlines(runtime, other, {}, []);
    });
  } finally {runtime.dispose();}
});
it("G11 select-all paste preserves matching target ids and removes other target groups", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true), g("source2", 8, 10)], columnGroups: [g("cols", 4, 5)]},
    {rowGroups: [g("matching", 2, 3), g("removed", 20, 21)], columnGroups: [g("removed-col", 11, 12)]}, 16, 40);
  try {await history(runtime, paste(runtime, all, 0, 0, other), () => {
    assertOutlines(runtime, id, {rowGroups: [g("source", 2, 3, true), g("source2", 8, 10)], columnGroups: [g("cols", 4, 5)]}, [2, 3]);
    assertOutlines(runtime, other, {rowGroups: [g("matching", 2, 3, true), g("outline-1", 8, 10)], columnGroups: [g("outline-2", 4, 5)]}, [2, 3]);
    const ids = Object.values(runtime.snapshot().document().sheets).flatMap(sheet => [...sheet.rowGroups ?? [], ...sheet.columnGroups ?? []].map(group => group.id));
    expect(ids).toHaveLength(6); expect(new Set(ids).size).toBe(6);
  });} finally {runtime.dispose();}
});
it.each(["copy", "cut", "cut indirect"] as const)("G12/G12b %s recalculates SUBTOTAL with exact cut-reference semantics", async kind => {
  const runtime = await fixture({rowGroups: [g("target", 9, 12, true)]});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: kind === "cut indirect" ? '=SUBTOTAL(109,INDIRECT("A10:A13"))' : "=SUBTOTAL(109,A10:A13)"},
      ...[9, 29].flatMap(start => [1, 2, 3, 4].map((n, offset) => ({row: start + offset, col: 0, input: String(n)}))),
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0});
    await history(runtime, kind === "copy" ? paste(runtime, rows(29, 32), 9) : move(rows(29, 32), 9), () => {
      assertOutlines(runtime, id, {rowGroups: []}, []);
      // Existing Excel-probed move semantics tombstone overwritten destination
      // references. G12b's direct formula therefore yields #REF!, not 10.
      expect(runtime.snapshot().cell(id, {row: 0, col: 0})?.value).toEqual(kind === "cut" ? {kind: "error", type: "#REF!"} : {kind: "number", value: 10});
      if (kind === "cut") expect(runtime.snapshot().cell(id, {row: 0, col: 0})?.input).toBe("=SUBTOTAL(109,#REF!)");
    });
  } finally {runtime.dispose();}
});
it("G13a rejects collapsed destination when all other rows are manually hidden", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)]}, {hiddenRows: {0: true, 1: true, 2: true, 3: true, 4: true, 7: true}}, 8);
  try {
    const before = runtime.snapshot(), published: unknown[] = [], stop = runtime.subscribe(() => published.push(runtime.snapshot()));
    expect(await runtime.execute(paste(runtime, rows(2, 3), 5, 0, other))).toEqual({status: "rejected", code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."});
    expect(runtime.snapshot()).toBe(before); expect(published).toEqual([]); stop();
  } finally {runtime.dispose();}
});
it("G13b rejects select-all paste from an outline.setCollapsed fully hidden sheet", async () => {
  const runtime = await fixture({rowGroups: [g("source", 0, 7)]}, {}, 8);
  try {
    expect((await runtime.execute({kind: "outline.setCollapsed", sheetId: id, axis: "row", groupId: "source", collapsed: true})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute(paste(runtime, all, 0, 0, other))).toEqual({status: "rejected", code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("G14 finite transfer keeps groups and hidden maps unchanged", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)]});
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 0, input: "finite"}]});
    await history(runtime, paste(runtime, area(2, 0), 10), () => assertOutlines(runtime, id, {rowGroups: [g("source", 2, 3, true)]}, [2, 3]));
  } finally {runtime.dispose();}
});
it("G19 sheet cut removes source groups and allocates target before source", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)], columnGroups: [g("cols", 4, 5)]}, {rowGroups: [g("removed", 20, 21)]});
  try {await history(runtime, move(all, 0, 0, other), () => {
    assertOutlines(runtime, id, {rowGroups: [], columnGroups: []}, []);
    assertOutlines(runtime, other, {rowGroups: [g("outline-1", 2, 3, true)], columnGroups: [g("outline-2", 4, 5)]}, [2, 3]);
  });} finally {runtime.dispose();}
});
it("capture and portable export retain copy-time collapse", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)]});
  try {
    const command = paste(runtime, rows(1, 4), 9);
    if (command.kind !== "range.paste") throw Error("Expected paste");
    expect(exportWorkbookRangeDocument(command.source).axisOutlines).toEqual({rows: [{start: 2, end: 3, collapsed: true}]});
    await runtime.execute({kind: "outline.setCollapsed", sheetId: id, axis: "row", groupId: "source", collapsed: false});
    expect(exportWorkbookRangeDocument(command.source).axisOutlines).toEqual({rows: [{start: 2, end: 3, collapsed: true}]});
    await history(runtime, command, () => assertOutlines(runtime, id,
      {rowGroups: [g("source", 2, 3), g("outline-1", 10, 11, true)]}, [10, 11]));
  } finally {runtime.dispose();}
});
it.each(["copy", "cut"] as const)("%s undo restores nextObject so outline.create reuses the paste allocation", async kind => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)]});
  try {
    const token = await history(runtime, kind === "copy" ? paste(runtime, rows(1, 4), 9) : move(rows(1, 4), 9), () => assertOutlines(runtime, id,
      {rowGroups: [...(kind === "copy" ? [g("source", 2, 3, true)] : []), g("outline-1", 10, 11, true)]}, kind === "copy" ? [2, 3, 10, 11] : [10, 11]));
    await runtime.restore(token, "undo");
    expect((await runtime.execute({kind: "outline.create", sheetId: id, axis: "row", start: 20, end: 21, collapsed: false})).status).toBe("committed");
    assertOutlines(runtime, id, {rowGroups: [g("source", 2, 3, true), g("outline-1", 20, 21)]}, [2, 3]);
  } finally {runtime.dispose();}
});
it("G16b does not merge retained adjacent children with equal collapse flags", async () => {
  const runtime = await fixture({rowGroups: [g("A", 0, 19), g("B", 2, 4), g("C", 5, 7)]});
  try {await history(runtime, paste(runtime, rows(29, 30), 14), () => assertOutlines(runtime, id,
    {rowGroups: [g("outline-1", 0, 13), g("B", 2, 4), g("C", 5, 7), g("outline-2", 16, 19)]}, []));} finally {runtime.dispose();}
});
it.each([false, true])("A1 adjacent captured groups collapsed=%s keep separate fresh ids and exact history", async collapsed => {
  const runtime = await fixture({rowGroups: [g("left", 1, 2, collapsed), g("right", 3, 4, collapsed)]});
  try {await history(runtime, paste(runtime, rows(1, 4), 9), () => assertOutlines(runtime, id,
    {rowGroups: [g("left", 1, 2, collapsed), g("right", 3, 4, collapsed),
      g("outline-1", 9, 10, collapsed), g("outline-2", 11, 12, collapsed)]},
    collapsed ? [1, 2, 3, 4, 9, 10, 11, 12] : []));} finally {runtime.dispose();}
});
it("A1 preserves three expanded nesting levels with fresh ids and exact history", async () => {
  const runtime = await fixture({rowGroups: [g("outer", 1, 8), g("middle", 2, 7), g("inner", 3, 6)]});
  try {await history(runtime, paste(runtime, rows(1, 8), 19), () => assertOutlines(runtime, id,
    {rowGroups: [g("outer", 1, 8), g("middle", 2, 7), g("inner", 3, 6),
      g("outline-1", 19, 26), g("outline-2", 20, 25), g("outline-3", 21, 24)]}, []));} finally {runtime.dispose();}
});
it("cross-sheet partial cut allocates target before source splits", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 7, true)]});
  try {await history(runtime, move(rows(4, 5), 19, 0, other), () => {
    assertOutlines(runtime, other, {rowGroups: [g("outline-1", 19, 20, true)]}, [19, 20]);
    assertOutlines(runtime, id, {rowGroups: [g("outline-2", 2, 3, true), g("outline-3", 6, 7, true)]}, [2, 3, 6, 7]);
  });} finally {runtime.dispose();}
});
it("same-sheet overlapping cut uses PRE profiles in one rebuild", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 5, true)], hiddenRows: {1: true}});
  try {await history(runtime, move(rows(1, 4), 3), () => assertOutlines(runtime, id,
    {rowGroups: [g("outline-1", 4, 6, true)], hiddenRows: {3: true}}, [3, 4, 5, 6]));} finally {runtime.dispose();}
});
it.each(["copy", "cut"] as const)("%s rejects exhausted outline identities atomically", async kind => {
  const runtime = await fixture({rowGroups: [g("outline-9007199254740990", 2, 3, true)]});
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute(kind === "copy" ? paste(runtime, rows(1, 4), 9) : move(rows(1, 4), 9)))
      .toEqual({status: "rejected", code: "identityExhausted", message: "Outline identity allocation is exhausted."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("self-paste compares the captured outline profile", async () => {
  const runtime = await fixture({rowGroups: [g("source", 2, 3, true)]});
  try {
    const command = paste(runtime, rows(1, 4), 1);
    expect((await runtime.execute(command)).status).toBe("unchanged");
    await runtime.execute({kind: "outline.setCollapsed", sheetId: id, axis: "row", groupId: "source", collapsed: false});
    await history(runtime, command, () => assertOutlines(runtime, id, {rowGroups: [g("source", 2, 3, true)]}, [2, 3]));
  } finally {runtime.dispose();}
});

it("differential segment rebuild matches naive per-lane copy/cut origins", async () => {
  let seed = 8731;
  const random = (count: number) => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % count;};
  const count = 32;
  const generate = (prefix: string) => {
    const groups: WorksheetOutlineGroup[] = [];
    const branch = (start: number, end: number, depth: number) => {
      if (depth > 3 || start > end || random(4) === 0) return;
      groups.push(g(`${prefix}-${groups.length}`, start, end, random(3) === 0));
      if (end - start < 3) return;
      const mid = Math.floor((start + end) / 2);
      branch(start + random(2), mid, depth + 1); branch(mid + 1, end - random(2), depth + 1);
    };
    branch(1, 27, 1); return groups;
  };
  // Each iteration has <=32 lanes. Random laminar depth, collapse, manual
  // hiding and overlapping/disjoint transfers; alternate axis/sheet/kind.
  for (let trial = 0; trial < 48; trial++) {
    const vertical = trial % 2 === 0, cut = trial % 3 !== 0, cross = trial % 4 < 2;
    const field = vertical ? "rowGroups" : "columnGroups", hiddenField = vertical ? "hiddenRows" : "hiddenColumns";
    const sourceGroups = generate("s"), targetGroups = generate("t");
    const sourceHidden = {[random(count)]: true}, targetHidden = {[random(count)]: true};
    const runtime = await fixture({[field]: sourceGroups, [hiddenField]: sourceHidden}, {[field]: targetGroups, [hiddenField]: targetHidden}, count);
    try {
      const from = random(23), length = 1 + random(8), to = random(count - length + 1), destId = cross ? other : id;
      const sourceRange = vertical ? rows(from, from + length - 1) : columns(from, from + length - 1);
      const command = cut ? move(sourceRange, vertical ? to : 0, vertical ? 0 : to, destId)
        : paste(runtime, sourceRange, vertical ? to : 0, vertical ? 0 : to, destId);
      const before = runtime.snapshot().document();
      // Capture clips first, then merges identical intervals with collapse OR.
      // Use only authored PRE groups; never the runtime's capture/rebuild output.
      const clipped = new Map<string, {start: number; end: number; collapsed: boolean}>();
      for (const group of before.sheets[id][field] ?? []) {
        const start = Math.max(from, group.start), end = Math.min(from + length - 1, group.end);
        if (start > end) continue;
        const key = `${start}:${end}`, existing = clipped.get(key);
        clipped.set(key, {start, end, collapsed: group.collapsed || !!existing?.collapsed});
      }
      const captured = [...clipped.values()].sort((a, b) => a.start - b.start || b.end - a.end);
      const reference = (sheetId: string, lane: number) => {
        // An exact same-sheet self-transfer is unchanged; it does not rebuild
        // from a clipped capture and lose the original surrounding topology.
        const selfTransfer = destId === id && from === to;
        const destinationLane = !selfTransfer && sheetId === destId && lane >= to && lane < to + length;
        const vacated = !selfTransfer && cut && sheetId === id && lane >= from && lane < from + length;
        const originSheet = destinationLane ? before.sheets[id] : before.sheets[sheetId];
        const originLane = destinationLane ? lane + from - to : lane;
        const family = destinationLane ? captured.map((group, index) => ({...group, key: `capture-${index}`}))
          : (originSheet[field] ?? []).map(group => ({...group, key: `target-${group.id}`}));
        const groups = vacated && !destinationLane ? [] : family.filter(group => group.start <= originLane && group.end >= originLane);
        return {groups, destinationLane, depth: groups.length,
          hidden: !destinationLane && vacated ? false : !!originSheet[hiddenField]?.[originLane] || groups.some(group => group.collapsed)};
      };
      const referenceTopology = (sheetId: string) => {
        const lanes = Array.from({length: count}, (_, lane) => reference(sheetId, lane));
        const intervals = new Map<string, {start: number; end: number; collapsed: boolean}>();
        // A1 is a graph of adjacent lanes at each depth. A deeper edge exists
        // only if its parent edge exists. Connected components give intervals.
        let parentEdges = Array<boolean>(count).fill(true);
        for (let depth = 0; depth < Math.max(...lanes.map(lane => lane.depth)); depth++) {
          const edges = lanes.map((lane, index) => {
            const left = lanes[index - 1], a = left?.groups[depth], b = lane.groups[depth];
            return !!a && !!b && parentEdges[index] && (a.key === b.key
              || left.destinationLane !== lane.destinationLane && a.collapsed === b.collapsed);
          });
          for (let start = 0; start < count; start++) {
            const group = lanes[start].groups[depth];
            if (!group) continue;
            let end = start;
            while (end + 1 < count && edges[end + 1]) end++;
            const key = `${start}:${end}`, identical = intervals.get(key);
            // A1's identical parent/child interval merge removes redundant
            // depth and ORs collapse, rather than dropping expanded nesting.
            intervals.set(key, {start, end, collapsed: group.collapsed || !!identical?.collapsed});
            start = end;
          }
          parentEdges = edges;
        }
        return [...intervals.values()].sort((a, b) => a.start - b.start || b.end - a.end);
      };
      const result = await runtime.execute(command);
      expect(result.status, `trial ${trial}: ${JSON.stringify(result)}`).not.toBe("rejected");
      for (const sheetId of [id, other]) {
        const after = runtime.snapshot().document().sheets[sheetId], groups = after[field] ?? [];
        expect(groups.map(({start, end, collapsed}) => ({start, end, collapsed})), `trial ${trial}, ${sheetId} A1 topology`)
          .toEqual(referenceTopology(sheetId));
        const expectedHidden: number[] = [], actualHidden: number[] = [];
        for (let lane = 0; lane < count; lane++) {
          const origin = reference(sheetId, lane);
          if (origin.hidden) expectedHidden.push(lane);
          if (after[hiddenField]?.[lane] || isWorksheetOutlineIndexHidden(groups, lane)) actualHidden.push(lane);
          expect(groups.filter(group => group.start <= lane && group.end >= lane).length, `trial ${trial}, ${sheetId}, lane ${lane}`).toBeLessThanOrEqual(origin.depth);
        }
        expect(actualHidden, `trial ${trial}, ${sheetId}`).toEqual(expectedHidden);
        expect(decodeDocumentOutline(groups, count, createCalculationBudget(DEFAULT_CALCULATION_LIMITS))).toEqual(groups);
        const seeds = [sheetId === destId ? {start: to, end: to + length - 1} : undefined,
          cut && sheetId === id ? {start: from, end: from + length - 1} : undefined].filter((s): s is {start: number; end: number} => !!s);
        const windows = [...seeds];
        for (const group of before.sheets[sheetId][field] ?? []) if (seeds.some(s => group.start <= s.end + 1 && group.end >= s.start - 1)) windows.push(group);
        const untouched = (before.sheets[sheetId][field] ?? []).filter(group => !windows.some(w => group.start <= w.end && group.end >= w.start));
        expect(groups.filter(group => untouched.some(old => old.id === group.id))).toEqual(untouched);
      }
      const ids = Object.values(runtime.snapshot().document().sheets).flatMap(sheet => [...sheet.rowGroups ?? [], ...sheet.columnGroups ?? []].map(group => group.id));
      expect(new Set(ids).size).toBe(ids.length);
      if (result.status === "committed") {
        const after = runtime.snapshot().document();
        await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
        await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      }
    } finally {runtime.dispose();}
  }
});
it.each([false, true])("G18 batch tiles collapsed=%s restore as one exact history entry", async collapsed => {
  const runtime = await fixture({rowGroups: [g("source", collapsed ? 2 : 1, collapsed ? 3 : 4, collapsed)]});
  try {
    const capture = runtime.snapshot().captureRange(id, rows(1, 4));
    await history(runtime, {kind: "workbook.batch", commands: [9, 13].map(row => ({kind: "range.paste", source: capture, targetSheetId: id, targetStart: {row, col: 0}}))}, () => {
      assertOutlines(runtime, id, {rowGroups: collapsed ? [g("source", 2, 3, true), g("outline-1", 10, 11, true), g("outline-2", 14, 15, true)]
        : [g("source", 1, 4), g("outline-2", 9, 16)]}, collapsed ? [2, 3, 10, 11, 14, 15] : []);
    });
  } finally {runtime.dispose();}
});
it("sparse outline preparation charges segments across a million-row axis and retains outside objects", () => {
  const state = createEmptyWorkbook({rows: 1048576, cols: 8});
  const outside = g("outside", 900100, 900200), target = {...state.document.sheets[id], rowGroups: [g("old", 0, 899999), outside]};
  const budget = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxExpressionSteps: 200, maxCellReads: 200, maxMaterializedCells: 200, maxDependencyEdges: 200});
  const allocator = createOutlineTransferAllocator({[id]: target}, state.identities.nextObject, budget);
  const result = prepareWholeAxisOutlines(target, {rows: []}, "rows", {topLeft: {row: 29, col: 0}, bottomRight: {row: 32, col: 7}},
    {row: 9, col: 0}, {rows: 1048576, cols: 8}, allocator, budget);
  expect(result).toEqual({targetGroups: {rowGroups: [g("outline-1", 0, 8), g("outline-2", 13, 899999), outside]}, sourceGroups: {}});
  expect(result.targetGroups.rowGroups?.[2]).toBe(outside); expect(allocator.nextObject).toBe(3);
  const empty = prepareWholeAxisOutlines(state.document.sheets[id], undefined, "rows", {topLeft: {row: 29, col: 0}, bottomRight: {row: 32, col: 7}},
    {row: 9, col: 0}, {rows: 1048576, cols: 8}, allocator, budget);
  expect(empty).toEqual({targetGroups: {}, sourceGroups: {}});
  const groups: WorksheetOutlineGroup[] = [];
  const unchanged = prepareWholeAxisOutlines({...state.document.sheets[id], rowGroups: groups}, undefined, "rows",
    {topLeft: {row: 29, col: 0}, bottomRight: {row: 32, col: 7}}, {row: 9, col: 0}, {rows: 1048576, cols: 8}, allocator, budget);
  expect(unchanged).toEqual({targetGroups: {}, sourceGroups: {}});
});
it("final-axis validation rejects a generated profile beyond the planned grid", () => {
  const state = createEmptyWorkbook({rows: 8, cols: 8});
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  // An erroneous caller grid must fail the final guard, never publish a group
  // outside that grid. Valid-input differential cases above check nesting too.
  expect(() => prepareWholeAxisOutlines(state.document.sheets[id], {rows: [{start: 2, end: 9, collapsed: true}]}, "rows",
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 15, col: 7}}, {row: 0, col: 0}, {rows: 8, cols: 8},
    createOutlineTransferAllocator(state.document.sheets, state.identities.nextObject, budget), budget)).toThrow("Invalid document outline group.");
});
it("allocation collision is rejected against workbook-wide PRE outlines", () => {
  const base = createEmptyWorkbook({rows: 40, cols: 8});
  const state = {...base, document: {...base.document, sheets: {[id]: {...base.document.sheets[id], columnGroups: [g("outline-1", 2, 3)]}}}};
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(() => prepareWholeAxisOutlines(state.document.sheets[id], {rows: [{start: 2, end: 3, collapsed: true}]}, "rows",
    {topLeft: {row: 1, col: 0}, bottomRight: {row: 4, col: 7}}, {row: 9, col: 0}, {rows: 40, cols: 8},
    createOutlineTransferAllocator(state.document.sheets, state.identities.nextObject, budget), budget)).toThrow("Outline identity already exists.");
  expect(state.identities.nextObject).toBe(1); expect(state.document.sheets[id].columnGroups).toEqual([g("outline-1", 2, 3)]);
});
it.each(["rows", "columns"] as const)("last-visible outline guard also covers %s", async axis => {
  const vertical = axis === "rows", field = vertical ? "rowGroups" : "columnGroups", hidden = vertical ? "hiddenRows" : "hiddenColumns";
  const runtime = await fixture({[field]: [g("source", 2, 3, true)]}, {[hidden]: {0: true, 1: true, 2: true, 3: true, 4: true, 7: true}}, 8);
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute(paste(runtime, vertical ? rows(2, 3) : columns(2, 3), vertical ? 5 : 0, vertical ? 0 : 5, other)))
      .toEqual({status: "rejected", code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("captures an axis-gated id-less family with absolute clipped intervals and collapse OR", () => {
  const sheet = {rowGroups: [g("outer", 0, 9), g("inner", 4, 9, true)], columnGroups: [g("col", 2, 3, true)]};
  const bounds = {topLeft: {row: 4, col: 0}, bottomRight: {row: 7, col: 7}};
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(captureAxisOutlines(sheet, "rows", bounds, budget)).toEqual({rows: [{start: 4, end: 7, collapsed: true}]});
  expect(captureAxisOutlines(sheet, "columns", bounds, budget)).toEqual({columns: [{start: 2, end: 3, collapsed: true}]});
  expect(captureAxisOutlines(sheet, undefined, bounds, budget)).toBeUndefined();
});
