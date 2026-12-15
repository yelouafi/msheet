import {afterEach, expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

const sheetId = "sheet-1", options = {sheetId, query: "old"};
const runtimes: ReturnType<typeof createWorkbookRuntime>[] = [];
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
async function fixture(protectedSheet: boolean) {
  const seed = createWorkbookRuntime({rows: 10, cols: 10}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "old"}, {row: 1, col: 0, input: "old"}, {row: 2, col: 0, input: "old"},
    {row: 3, col: 0, input: "old"}, {row: 4, col: 0, input: "old"}, {row: 0, col: 1, input: "old"},
  ]})).status).toBe("committed");
  expect((await seed.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {locked: false}}]})).status).toBe("committed");
  const document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    rowFormats: [{start: 4, end: 4, format: {locked: false}}], columnFormats: [{start: 1, end: 1, format: {locked: false}}],
    ...(protectedSheet ? {protection: {permissions, editableRanges: [
      {name: "Open", ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}], access: {kind: "open" as const}},
      {name: "Password", ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}], access: {kind: "password" as const, verifier: {kind: "legacy" as const, hash: "ABCD"}}},
    ]}} : {}),
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); return loaded.runtime;
}

it("replaceable Find classifies protection, cell unlocks, open/password ranges and both axis unlocks", async () => {
  const runtime = await fixture(true), before = runtime.snapshot();
  expect(before.findCells(options).map(m => m.address)).toEqual(["A1", "B1", "A2", "A3", "A4", "A5"]);
  expect(before.findCells({...options, replaceableOnly: true}).map(m => m.address)).toEqual(["B1", "A2", "A3", "A5"]);
  expect(before.findCells({...options, replaceableOnly: true, searchBy: "columns"}).map(m => m.address)).toEqual(["A2", "A3", "A5", "B1"]);
  expect(before.findCells(options).map(m => before.findMatchReplaceBlock(m)))
    .toEqual(["protected", undefined, undefined, undefined, "protected", undefined]);
  const targets = before.findReplaceTargets(options);
  expect(targets.matches.map(m => m.address)).toEqual(["B1", "A2", "A3", "A5"]);
  expect(targets.protectedBlocked).toBe(true);
  expect(before.findReplaceTargets({...options, searchBy: "columns"}).matches.map(m => m.address)).toEqual(["A2", "A3", "A5", "B1"]);
  expect(runtime.snapshot()).toBe(before);
});

it("unprotected Find excludes no additional matches and Replace All retains locked matches", async () => {
  const unprotected = await fixture(false), protectedRuntime = await fixture(true);
  expect(unprotected.snapshot().findCells({...options, replaceableOnly: true}).map(m => m.address)).toEqual(["A1", "B1", "A2", "A3", "A4", "A5"]);
  expect(unprotected.snapshot().findReplaceTargets(options).matches.map(m => m.address)).toEqual(["A1", "B1", "A2", "A3", "A4", "A5"]);
  expect(unprotected.snapshot().findReplaceTargets(options).protectedBlocked).toBe(false);
  expect(unprotected.snapshot().findMatchReplaceBlock({sheetId, row: 0, col: 0})).toBeUndefined();
  expect(protectedRuntime.snapshot().findReplacements({...options, replacement: "new"}).map(r => [r.match.address, r.input, r.count]))
    .toEqual([["A1", "new", 1], ["B1", "new", 1], ["A2", "new", 1], ["A3", "new", 1], ["A4", "new", 1], ["A5", "new", 1]]);
});


it.each([3, 5, 6])("three locked matches require six reads for scan and classification at limit %s", async maxCellReads => {
  const seed = createWorkbookRuntime({rows: 10, cols: 10}, error => {throw error;}); runtimes.push(seed);
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "old"}, {row: 1, col: 0, input: "old"}, {row: 2, col: 0, input: "old"},
  ]})).status).toBe("committed");
  expect((await seed.execute({kind: "sheet.protect", sheetId, definition: {permissions}})).status).toBe("committed");
  const loaded = loadWorkbookRuntime(seed.snapshot().document(), {calculationLimits: {maxCellReads}}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime; runtimes.push(runtime);
  const before = runtime.snapshot();
  expect(before.findCells(options).map(m => m.address)).toEqual(["A1", "A2", "A3"]);
  if (maxCellReads < 6) {
    expect(() => before.findReplaceTargets(options)).toThrow("Calculation limit exceeded: maxCellReads");
    expect(() => before.findCells({...options, replaceableOnly: true})).toThrow("Calculation limit exceeded: maxCellReads");
  } else {
    expect(before.findReplaceTargets(options)).toEqual({matches: [], protectedBlocked: true});
    expect(before.findCells({...options, replaceableOnly: true})).toEqual([]);
  }
  expect(before.findReplacements({...options, replacement: "new"}).map(r => [r.match.address, r.input, r.count]))
    .toEqual([["A1", "new", 1], ["A2", "new", 1], ["A3", "new", 1]]);
  expect(runtime.snapshot()).toBe(before);
});
