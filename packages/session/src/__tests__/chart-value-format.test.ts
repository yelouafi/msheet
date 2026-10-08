import { expect, it, vi } from "vitest";
import { getWorkbookChartValueDisplayFormat } from "../chart-value-format";
import { DISPLAY_FORMAT_PLAIN_TEXT } from "@msheet/formula/display-format";

it("uses exact sample provenance, skips absent/plain-text cells, and stops at the first number format", () => {
  const format = vi.fn((sheetId: string) => ({format: {displayFormat: sheetId === "text" ? DISPLAY_FORMAT_PLAIN_TEXT : "0.00%"}}));
  const data = {series: [{points: [{y: {cell: null}}, {y: {cell: {sheetId: "text", row: 1, col: 2}}}]},
    {points: [{y: {cell: {sheetId: "other", row: 7, col: 9}}}, {y: {cell: {sheetId: "unused", row: 0, col: 0}}}]}]};
  expect(getWorkbookChartValueDisplayFormat({chartData: () => data, format}, "chart")).toBe("0.00%");
  expect(format.mock.calls).toEqual([["text", {sheetId: "text", row: 1, col: 2}], ["other", {sheetId: "other", row: 7, col: 9}]]);
});

it("returns no inherited format for unresolved charts without requesting cell reads", () => {
  const format = vi.fn(() => ({}));
  expect(getWorkbookChartValueDisplayFormat({chartData: () => null, format}, "missing")).toBeNull();
  expect(format).not.toHaveBeenCalled();
});
