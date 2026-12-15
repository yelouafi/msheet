import {expect, it} from "vitest";
import {spansWholeAxis} from "../cell-address";

it("derives whole coverage from worksheet endpoints independently on each axis", () => {
  expect(spansWholeAxis({start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}, "row")).toBe(true);
  expect(spansWholeAxis({start: {row: 4, col: 0}, end: {row: 4, col: 16383}}, "col")).toBe(true);
  expect(spansWholeAxis({start: {row: 0, col: 2}, end: {row: 99, col: 2}}, "row")).toBe(false);
  expect(spansWholeAxis({start: {row: 1048575, col: 2}, end: {row: 0, col: 2}}, "row")).toBe(true);
  expect(spansWholeAxis({start: {row: 10, col: 2}, end: {row: 1048575, col: 2}}, "row")).toBe(false);
  expect(spansWholeAxis({start: {row: 0, col: 1}, end: {row: 0, col: 16383}}, "col")).toBe(false);
});
