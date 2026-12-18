import {expect, it} from "vitest";
import {WORKSHEET_ZOOM_MIN, WORKSHEET_ZOOM_MAX, WORKSHEET_ZOOM_DEFAULT, WORKSHEET_ZOOM_STEP, normalizeWorksheetZoom} from "../index";

it("exports the Excel zoom bounds, default and step", () => {
  expect([WORKSHEET_ZOOM_MIN, WORKSHEET_ZOOM_MAX, WORKSHEET_ZOOM_DEFAULT, WORKSHEET_ZOOM_STEP]).toEqual([10, 400, 100, 10]);
});
it.each([[5, 10], [999, 400], [84.6, 85], [10, 10], [400, 400], [100, 100]])(
  "normalizes finite zoom %s to %s", (input, expected) => {
    expect(normalizeWorksheetZoom(input)).toBe(expected);
  });
it.each([NaN, Infinity, -Infinity])("rejects non-finite zoom %s", zoom => {
  expect(() => normalizeWorksheetZoom(zoom)).toThrow("Worksheet zoom must be finite.");
});
