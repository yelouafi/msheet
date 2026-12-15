import { describe, expect, it } from "vitest";
import type { SelectionState } from "../types";
import {
  coalesceSelectionRanges,
  createSelection,
  getSelectionBounds,
  isCellInRange,
  isCellSelected,
  iterateRange,
  iterateSelection,
  normalizeRange,
} from "../selection";

describe("selection", () => {
  it("normalizes ranges and tests membership", () => {
    const range = {
      start: { row: 3, col: 4 },
      end: { row: 1, col: 2 },
    };

    expect(normalizeRange(range)).toEqual({
      topLeft: { row: 1, col: 2 },
      bottomRight: { row: 3, col: 4 },
    });
    expect(isCellInRange(range, 2, 3)).toBe(true);
    expect(isCellInRange(range, 0, 3)).toBe(false);
  });

  it("iterates ranges and selections in row-major order", () => {
    const selection: SelectionState = {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 1, col: 2 } },
        { start: { row: 3, col: 0 }, end: { row: 3, col: 0 } },
      ],
    };

    expect([...iterateRange(selection.ranges[0])]).toEqual([
      { row: 0, col: 1 },
      { row: 0, col: 2 },
      { row: 1, col: 1 },
      { row: 1, col: 2 },
    ]);
    expect([...iterateSelection(selection)]).toEqual([
      { row: 0, col: 1 },
      { row: 0, col: 2 },
      { row: 1, col: 1 },
      { row: 1, col: 2 },
      { row: 3, col: 0 },
    ]);
  });

  it("coalesces overlapping and adjacent ranges into compact non-overlapping rectangles", () => {
    expect(coalesceSelectionRanges([
      { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
      { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
      { start: { row: 4, col: 0 }, end: { row: 4, col: 0 } },
    ])).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 1, col: 2 } },
      { start: { row: 2, col: 1 }, end: { row: 2, col: 2 } },
      { start: { row: 4, col: 0 }, end: { row: 4, col: 0 } },
    ]);
  });

  it("computes aggregate selection bounds and selected cells", () => {
    const selection: SelectionState = {
      activeCell: { row: 3, col: 1 },
      ranges: [
        { start: { row: 5, col: 2 }, end: { row: 4, col: 3 } },
        { start: { row: 1, col: 7 }, end: { row: 2, col: 6 } },
      ],
    };

    expect(getSelectionBounds(selection)).toEqual({
      topLeft: { row: 1, col: 2 },
      bottomRight: { row: 5, col: 7 },
    });
    expect(isCellSelected(selection, 4, 3)).toBe(true);
    expect(isCellSelected(selection, 3, 3)).toBe(false);
  });

  it("accounts actual rectangle union work and can abort without mutating input", () => {
    const ranges = Array.from({length: 2000}, (_, row) => ({start: {row, col: 0}, end: {row, col: 100_000_000}}));
    const before = structuredClone(ranges);
    let charged = 0;
    expect(coalesceSelectionRanges(ranges, {charge: units => {charged += units; if (charged > 25_000) throw new Error("work limit");}}))
      .toEqual([{start: {row: 0, col: 0}, end: {row: 1999, col: 100_000_000}}]);
    expect(charged).toBeLessThan(25_000);
    let remaining = 5000;
    expect(() => coalesceSelectionRanges(ranges, {charge: units => {remaining -= units; if (remaining < 0) throw new Error("work limit");}})).toThrow("work limit");
    expect(ranges).toEqual(before);
  });

  it("creates a single-cell selection", () => {
    const coord = { row: 8, col: 9 };

    expect(createSelection(coord)).toEqual({
      activeCell: coord,
      ranges: [{ start: coord, end: coord }],
    });
  });
});

it("coalesces common whole intent and makes mixed finite contributors finite", () => {
  expect(coalesceSelectionRanges([
    {start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"},
    {start: {row: 0, col: 3}, end: {row: 19, col: 3}, whole: "columns"},
  ])).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 3}, whole: "columns"}]);
  expect(coalesceSelectionRanges([
    {start: {row: 0, col: 0}, end: {row: 3, col: 25}, whole: "rows"},
    {start: {row: 4, col: 0}, end: {row: 5, col: 25}, whole: "rows"},
  ])).toEqual([{start: {row: 0, col: 0}, end: {row: 5, col: 25}, whole: "rows"}]);
  expect(coalesceSelectionRanges([
    {start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"},
    {start: {row: 4, col: 2}, end: {row: 4, col: 2}},
  ])).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 2}}]);
  expect(coalesceSelectionRanges([
    {start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"},
    {start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"},
  ])).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "columns"}]);
});


it("drops whole flags from partial column pieces in a cross-shaped union", () => {
  expect(coalesceSelectionRanges([
    {start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"},
    {start: {row: 4, col: 0}, end: {row: 4, col: 9}, whole: "rows"},
  ])).toEqual([
    {start: {row: 0, col: 2}, end: {row: 3, col: 2}},
    {start: {row: 4, col: 0}, end: {row: 4, col: 9}},
    {start: {row: 5, col: 2}, end: {row: 19, col: 2}},
  ]);
});
