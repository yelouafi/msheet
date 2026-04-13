import { describe, expect, it } from "vitest";
import {
  DISPLAY_FORMAT_CURRENCY,
  DISPLAY_FORMAT_PERCENT,
  DISPLAY_FORMAT_SCIENTIFIC,
  formatCellScalarValue,
  stepDisplayFormatFractionDigits,
} from "../display-format";
import { numberBackend } from "../numeric";

describe("display format helpers", () => {
  it("formats percent values", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(0.1012),
        { displayFormat: DISPLAY_FORMAT_PERCENT },
      ),
    ).toBe("10.12%");
  });

  it("formats scientific values", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1000.12),
        { displayFormat: DISPLAY_FORMAT_SCIENTIFIC },
      ),
    ).toBe("1.00E+03");
  });

  it("formats currency values", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1000.12),
        { displayFormat: DISPLAY_FORMAT_CURRENCY },
      ),
    ).toBe("$1,000.12");
  });

  it("steps decimal places for standard formats", () => {
    expect(stepDisplayFormatFractionDigits("$#,##0.00", -1)).toBe("$#,##0.0");
    expect(stepDisplayFormatFractionDigits("$#,##0.00", 1)).toBe("$#,##0.000");
  });

  it("steps decimal places for scientific formats", () => {
    expect(stepDisplayFormatFractionDigits("0.00E+00", -1)).toBe("0.0E+00");
    expect(stepDisplayFormatFractionDigits("0.00E+00", 1)).toBe("0.000E+00");
  });
});
