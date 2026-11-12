import {expect, it} from "vitest";
import {readNumberFormatScale} from "../numeric";
it.each([
  ["0%", 100], ["0.00%", 100], ["(0%)", 100], ["0%%", 10000], ["0,%", 0.1],
  ['0"%"', 1], ["0\\%", 1], ["0.00E+00%", undefined], ["General", undefined],
] as const)("reads numeric pattern %s scale without treating literals or scientific suffixes as percent", (pattern, scale) => {
  expect(readNumberFormatScale(pattern)).toBe(scale);
});
