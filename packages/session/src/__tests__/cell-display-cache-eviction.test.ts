import {numberBackend} from "@msheet/core/numeric";
import {beforeEach, expect, it} from "vitest";
import {__resetDisplayCacheForTests, formatCellDisplay} from "../cell-display";

// Observable contract: formatting an equal cell twice returns the same cached
// payload object; entries that fall out of the bounded cache are recomputed.
const cellFor = (n: number) => ({input: String(n), value: numberBackend.fromNumber(n)});
beforeEach(() => __resetDisplayCacheForTests());

it("returns the identical payload for an equal cell while it is cached", () => {
  const first = formatCellDisplay(cellFor(1));
  expect(formatCellDisplay(cellFor(1))).toBe(first);
});

it("recomputes a cold entry after more than the cache limit of distinct cells, but keeps a recently used one", () => {
  const cold = formatCellDisplay(cellFor(0));
  const hot = formatCellDisplay(cellFor(1));
  expect(formatCellDisplay(cellFor(0))).toBe(cold);
  for (let n = 2; n < 5000; n++) {
    formatCellDisplay(cellFor(n));
    if (n % 100 === 0) expect(formatCellDisplay(cellFor(1))).toBe(hot);
  }
  expect(formatCellDisplay(cellFor(1))).toBe(hot);
  const recomputed = formatCellDisplay(cellFor(0));
  expect(recomputed).not.toBe(cold);
  expect(recomputed).toEqual(cold);
});
