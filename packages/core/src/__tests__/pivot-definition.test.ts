import {expect, it} from "vitest";
import {PIVOT_TABLE_PALETTES} from "../pivot-definition";

it("keeps the fixed Pivot palette shared by rendering and XLSX at its literal reference colors", () => {
  expect(PIVOT_TABLE_PALETTES).toEqual({
    lightGreen: {bandedColumnFill: "#f6fbf3", bandedRowFill: "#edf6e9", headerFill: "#d9ead3", headerText: "#1f2937", rowHeaderFill: "#f2f8ef", totalFill: "#e2f0d9"},
    mediumGreen: {bandedColumnFill: "#f2f8ee", bandedRowFill: "#e7f1e2", headerFill: "#548235", headerText: "#ffffff", rowHeaderFill: "#e2f0d9", totalFill: "#c6e0b4"},
  });
});
