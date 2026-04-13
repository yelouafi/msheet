import { describe, expect, it } from "vitest";
import { formatCellValue } from "../cell-display";
import { numberBackend } from "../../engine/numeric";

describe("formatCellValue", () => {
  it("hides binary float noise in general display", () => {
    expect(formatCellValue({
      input: "=0.1+0.2",
      value: numberBackend.fromNumber(0.1 + 0.2),
    })).toBe("0.3");
  });

  it("supports decimal placeholder formats", () => {
    expect(formatCellValue({
      input: "1.2",
      value: numberBackend.fromNumber(1.2),
      format: { displayFormat: "0.00" },
    })).toBe("1.20");
  });

  it("supports grouped decimal formats", () => {
    expect(formatCellValue({
      input: "1000.5",
      value: numberBackend.fromNumber(1000.5),
      format: { displayFormat: "#,##0.00" },
    })).toBe("1,000.50");
  });
});
