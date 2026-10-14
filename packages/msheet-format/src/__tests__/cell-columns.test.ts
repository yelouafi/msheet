import {expect, it} from "vitest";
import {decodeRuns, encodeRuns} from "../cell-columns";

it("preserves gapped rows, descending rows and original adjacency order", () => {
  const coordinates = [{row: 4, col: 0}, {row: 4, col: 2}, {row: 4, col: 3}, {row: 1, col: 1}];
  expect(encodeRuns(coordinates)).toEqual([4, 0, 1, 4, 2, 2, 1, 1, 1]);
  expect(Array.from(decodeRuns([4, 0, 1, 4, 2, 2, 1, 1, 1], [4, 4]))).toEqual(coordinates);
});

it("rejects a short column before expanding coordinate runs", () => {
  expect(() => decodeRuns([0, 0, 3], [3, 2])).toThrowError(expect.objectContaining({
    code: "invalid-document", message: "Native column length does not match coordinate runs.",
  }));
});

it("rejects a rounded end-coordinate overflow with matching column lengths", () => {
  expect(() => decodeRuns([0, Number.MAX_SAFE_INTEGER, 2], [2, 2])).toThrowError(expect.objectContaining({
    code: "invalid-document", message: "Native coordinate run overflows or is invalid.",
  }));
});


it("validates later triples eagerly before exposing any coordinate", () => {
  expect(() => decodeRuns([0, 0, 3, 1, 0, 0], [3])).toThrowError(expect.objectContaining({
    code: "invalid-document", message: "Native coordinate run overflows or is invalid.",
  }));
  expect(() => decodeRuns([0, 0, 3, 1], [3])).toThrowError(expect.objectContaining({code: "invalid-document"}));
  expect(() => decodeRuns([0, 0, Number.MAX_SAFE_INTEGER, 1, 0, 1], [])).toThrowError(expect.objectContaining({code: "invalid-document"}));
});

it("replays empty and safe-integer coordinates without narrowing above 32 bits", () => {
  const empty = decodeRuns([], [0, 0]);
  expect(empty.length).toBe(0); expect(Array.from(empty)).toEqual([]);
  const runs = decodeRuns([4_294_967_296, 4_294_967_297, 2, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER, 1], [3]);
  expect(runs.length).toBe(3);
  const expected = [{row: 4_294_967_296, col: 4_294_967_297}, {row: 4_294_967_296, col: 4_294_967_298},
    {row: Number.MAX_SAFE_INTEGER, col: Number.MAX_SAFE_INTEGER}];
  expect(Array.from(runs)).toEqual(expected); expect(Array.from(runs)).toEqual(expected);
});
