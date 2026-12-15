import {LocationCodec, type LocationKey} from "../internal/location-codec";
import {describe, expect, it} from "vitest";
import {CellEditor} from "../internal/cell-store";
import type {CalculatedCell} from "../model/workbook";
import {
  collapseSpillMembers, createSpillClaims, isValidSpillClaim, scanSpillRivals, spillCells, spillRectsOverlap,
  type Location,
} from "../features/spill-claims";

const locations = new LocationCodec(["s"]);
const at = (row: number, col: number, sheetId = "s"): Location => ({sheetId, row, col});
const key = (row: number, col: number) => locations.key(at(row, col));

describe("claimWinner", () => {
  // Two rivals contest the cell (2,2): the spill anchored at (1,1) and the one at (2,0).
  const upperLeft = key(1, 1), lower = key(2, 0), cell = key(2, 2);
  const winner = (held: Location | undefined, released: LocationKey[] = [], a = upperLeft, b = lower) =>
    createSpillClaims(locations, () => new Map(held ? [[cell, held]] : []), new Set(released)).claimWinner(a, b, [cell]);

  it("keeps the spill that held the cell over the upper-left one", () => {
    expect(winner(at(2, 0))).toBe(lower);
    expect(winner(at(2, 0), [], lower, upperLeft)).toBe(lower);
  });
  it("keeps the upper-left anchor when neither held the cell", () => {
    expect(winner(undefined)).toBe(upperLeft);
    expect(winner(undefined, [], lower, upperLeft)).toBe(upperLeft);
    expect(winner(at(5, 5))).toBe(upperLeft);
  });
  it("ranks the same row by column", () => {
    expect(winner(undefined, [], key(3, 4), key(3, 2))).toBe(key(3, 2));
  });
  it("treats a held claim whose anchor was rewritten by a placement as unheld", () => {
    expect(winner(at(2, 0), [lower])).toBe(upperLeft);
  });
  it("reads the holders as of each call, so a restart that adopts new holders is seen", () => {
    let holders = new Map<LocationKey, Location>();
    const {claimWinner} = createSpillClaims(locations, () => holders, new Set());
    expect(claimWinner(upperLeft, lower, [cell])).toBe(upperLeft);
    holders = new Map([[cell, at(2, 0)]]);
    expect(claimWinner(upperLeft, lower, [cell])).toBe(lower);
  });
  it("uses held and coordinate priority independently of coordinate discovery and keeps empty footprints clear", () => {
    for (const reverse of [false, true]) {
      const scope = new LocationCodec(["s"]), upper = at(1, 1), lower = at(2, 0);
      for (const anchor of reverse ? [lower, upper] : [upper, lower]) scope.key(anchor);
      const upperId = scope.key(upper)!, lowerId = scope.key(lower)!, overlap = scope.key(at(2, 2));
      const {claimWinner} = createSpillClaims(scope, () => new Map([[overlap, lower]]), new Set());
      expect(claimWinner(upperId, lowerId, [overlap])).toBe(lowerId);
      const unheld = createSpillClaims(scope, () => new Map(), new Set());
      expect(unheld.claimWinner(lowerId, upperId, [overlap])).toBe(upperId);
      const empty = scanSpillRivals(scope, upper, 32, 32, new Map(), new Map());
      expect(empty.contested).toEqual([]); expect(empty.placedRivals.size).toBe(0); expect(empty.hintedRivals.size).toBe(0);
    }
  });
});

describe("the valid-claim predicate", () => {
  const rect = (row: number, col: number, height: number, width: number) => ({row, col, height, width});
  it("accepts a claim inside the grid and the array limit, up to the edges", () => {
    expect(isValidSpillClaim(rect(1, 1, 2, 2), 10, 10, 4)).toBe(true);
    expect(isValidSpillClaim(rect(8, 8, 2, 2), 10, 10, 4)).toBe(true);
  });
  it("rejects a claim that leaves the grid by a row or a column", () => {
    expect(isValidSpillClaim(rect(9, 0, 2, 1), 10, 10, 100)).toBe(false);
    expect(isValidSpillClaim(rect(0, 9, 1, 2), 10, 10, 100)).toBe(false);
  });
  it("rejects a claim over maxArrayCells, without multiplying the extent", () => {
    expect(isValidSpillClaim(rect(0, 0, 2, 3), 10, 10, 5)).toBe(false);
    expect(isValidSpillClaim(rect(0, 0, 2, 3), 10, 10, 6)).toBe(true);
    expect(isValidSpillClaim(rect(0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER), Infinity, Infinity, 1_000_000)).toBe(false);
  });
  it("decides overlap between rectangles, edge-touching excluded", () => {
    expect(spillRectsOverlap(rect(0, 0, 2, 2), rect(1, 1, 2, 2))).toBe(true);
    expect(spillRectsOverlap(rect(0, 0, 3, 3), rect(1, 1, 1, 1))).toBe(true);
    expect(spillRectsOverlap(rect(0, 0, 2, 2), rect(2, 0, 2, 2))).toBe(false);
    expect(spillRectsOverlap(rect(0, 0, 2, 2), rect(0, 2, 2, 2))).toBe(false);
  });
});

describe("spillCells and scanSpillRivals", () => {
  it("keeps claims without child aliases empty", () => {
    const scope = new LocationCodec(["s"]), editor = new CellEditor<{readonly height: number; readonly width: number}>(null);
    editor.set(7, 8, {height: 1, width: 1});
    expect(spillCells(scope, {s: editor.finish().cells}).size).toBe(0);
  });
  it("reuses one anchor per footprint and omits moved claims past the global edge", () => {
    const editor = new CellEditor<{readonly height: number; readonly width: number}>(null);
    editor.set(262144, 0, {height: 1, width: 3});
    editor.set(1048575, 16382, {height: 1, width: 3});
    const aliases = spillCells(locations, {s: editor.finish().cells});
    expect(aliases.size).toBe(3);
    expect(aliases.get(key(262144, 1))).toEqual(at(262144, 0));
    expect(aliases.get(key(262144, 2))).toBe(aliases.get(key(262144, 1)));
    expect(aliases.get(key(1048575, 16383))).toEqual(at(1048575, 16382));
  });
  it("maps each non-anchor cell of the given spills to its anchor", () => {
    const editor = new CellEditor<{readonly height: number; readonly width: number}>(null);
    editor.set(1, 1, {height: 1, width: 2});
    const aliases = spillCells(locations, {s: editor.finish().cells});
    expect([...aliases]).toEqual([[key(1, 2), at(1, 1)]]);
  });
  it("splits rivals into placed and hinted, and never counts the spill's own anchor", () => {
    const placed = new Map([[key(0, 1), at(0, 1)]]);
    const hint = new Map([[key(1, 0), at(1, 0)], [key(0, 1), at(9, 9)]]);
    const scan = scanSpillRivals(locations, at(0, 0), 2, 2, placed, hint);
    expect([...scan.placedRivals]).toEqual([[key(0, 1), [key(0, 1)]]]);
    expect([...scan.hintedRivals]).toEqual([[key(1, 0), [key(1, 0)]]]);
    expect(scan.contested.length).toBe(4);
    expect(new Set(scan.contested)).toEqual(new Set([key(0, 0), key(0, 1), key(1, 0)]));
  });
});

describe("collapseSpillMembers", () => {
  const anchor: CalculatedCell = {value: {kind: "number", value: 1}, spill: {kind: "anchor", height: 2, width: 2}} as CalculatedCell;
  const child: CalculatedCell = {value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 1, col: 1}}} as CalculatedCell;
  const setup = () => {
    const editor = new CellEditor<CalculatedCell>(null);
    editor.set(1, 1, anchor);
    for (const [row, col] of [[1, 2], [2, 1], [2, 2]]) editor.set(row, col, child);
    editor.set(3, 3, child);
    const aliases = new Map([[key(1, 2), at(1, 1)], [key(2, 1), at(1, 1)], [key(2, 2), at(1, 1)], [key(3, 3), at(7, 7)]]);
    return {editor, aliases};
  };

  it("deletes the members and their aliases, keeps the anchor and other spills, and returns the extent", () => {
    const {editor, aliases} = setup();
    expect(collapseSpillMembers(locations, editor, aliases, at(1, 1))).toEqual({height: 2, width: 2});
    expect([1, 2].flatMap(r => [1, 2].map(c => editor.read(r, c).present))).toEqual([true, false, false, false]);
    expect(editor.read(3, 3).present).toBe(true);
    expect([...aliases.keys()]).toEqual([key(3, 3)]);
  });
  it("does nothing when the cell is not a spill anchor", () => {
    const {editor, aliases} = setup();
    expect(collapseSpillMembers(locations, editor, aliases, at(1, 2))).toBeUndefined();
    expect(collapseSpillMembers(locations, editor, aliases, at(5, 5))).toBeUndefined();
    expect(editor.read(2, 2).present).toBe(true);
    expect(aliases.size).toBe(4);
  });
});
