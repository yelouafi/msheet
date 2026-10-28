import {expect, it} from "vitest";
import {pivotNameKey} from "../index";

it.each([
  [" PivotTable1 ", "PIVOTTABLE1"], ["Cafe\u0301", "CAFÉ"], ["café", "CAFÉ"], ["straße", "STRASSE"],
])("normalizes PivotTable identity %s to %s", (name, expected) => {
  expect(pivotNameKey(name)).toBe(expected);
});
