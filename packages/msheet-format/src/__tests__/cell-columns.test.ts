import {expect, it} from "vitest";
import {decodeRuns, encodeRuns} from "../cell-columns";

it("preserves gapped rows, descending rows and original adjacency order", () => {
  const coordinates = [{row: 4, col: 0}, {row: 4, col: 2}, {row: 4, col: 3}, {row: 1, col: 1}];
  expect(encodeRuns(coordinates)).toEqual([4, 0, 1, 4, 2, 2, 1, 1, 1]);
  expect(decodeRuns([4, 0, 1, 4, 2, 2, 1, 1, 1], [4, 4])).toEqual(coordinates);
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
