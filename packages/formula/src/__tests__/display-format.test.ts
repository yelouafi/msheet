import { describe, expect, it } from "vitest";
import {
  buildInferredPercentDisplayFormat,
  buildCurrencyDisplayFormat,
  DISPLAY_FORMAT_CURRENCY,
  DISPLAY_FORMAT_DATE,
  DISPLAY_FORMAT_DATE_TIME,
  DISPLAY_FORMAT_DURATION,
  DISPLAY_FORMAT_PERCENT,
  DISPLAY_FORMAT_SCIENTIFIC,
  DISPLAY_FORMAT_TIME,
  formatCellDisplay,
  formatCellScalarValue,
  getCellDisplayTextColor,
  getDisplayFormatLabel,
  inferTemporalInputKindFromDisplayFormat,
  inferNumberInputScaleFromDisplayFormat,
  stepDisplayFormatFractionDigits,
} from "../display-format";
import { numberBackend } from "@msheet/core/numeric";

describe("display format helpers", () => {
  it("formats percent values", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(0.1012),
        { displayFormat: DISPLAY_FORMAT_PERCENT },
      ),
    ).toBe("10.12%");
  });

  it("infers zero or two percent decimal places", () => {
    const inferredPercent = buildInferredPercentDisplayFormat(3);

    expect(inferredPercent).toBe("0.00%");
    expect(buildInferredPercentDisplayFormat(0)).toBe("0%");

    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(0.2),
        { displayFormat: inferredPercent },
      ),
    ).toBe("20.00%");
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(0.205),
        { displayFormat: inferredPercent },
      ),
    ).toBe("20.50%");
    expect(getDisplayFormatLabel(inferredPercent)).toBe("Percent");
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

  it("formats configured currency preset patterns", () => {
    const euroCurrency = buildCurrencyDisplayFormat("€");

    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1000.12),
        { displayFormat: euroCurrency },
      ),
    ).toBe("€1,000.12");
    expect(getDisplayFormatLabel(euroCurrency, "€")).toBe("Currency");
  });

  it("formats date values from spreadsheet serial numbers", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(39717),
        { displayFormat: DISPLAY_FORMAT_DATE },
      ),
    ).toBe("9/26/2008");
  });

  it("formats time values from spreadsheet serial numbers", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(39717.665972222225),
        { displayFormat: DISPLAY_FORMAT_TIME },
      ),
    ).toBe("3:59:00 PM");
  });

  it("formats date-time values from spreadsheet serial numbers", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(39717.665972222225),
        { displayFormat: DISPLAY_FORMAT_DATE_TIME },
      ),
    ).toBe("9/26/2008 15:59:00");
  });

  it("infers temporal semantics from the selected display-format section", () => {
    expect(inferTemporalInputKindFromDisplayFormat("yyyy-mm-dd", 46023))
      .toBe("date");
    expect(inferTemporalInputKindFromDisplayFormat("h:mm:ss AM/PM", 0.5))
      .toBe("time");
    expect(inferTemporalInputKindFromDisplayFormat(
      "yyyy-mm-dd h:mm",
      46023.5,
    )).toBe("date-time");
    expect(inferTemporalInputKindFromDisplayFormat(
      "[<1]h:mm;yyyy-mm-dd",
      0.5,
    )).toBe("time");
    expect(inferTemporalInputKindFromDisplayFormat(
      "[<1]h:mm;yyyy-mm-dd",
      46023,
    )).toBe("date");
    expect(inferTemporalInputKindFromDisplayFormat("0.00", 46023))
      .toBeUndefined();
    expect(inferTemporalInputKindFromDisplayFormat("[h]:mm:ss", 1.5))
      .toBeUndefined();
  });

  it("formats durations from spreadsheet serial numbers", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1.0006944444444446),
        { displayFormat: DISPLAY_FORMAT_DURATION },
      ),
    ).toBe("24:01:00");
  });

  it("steps decimal places for standard formats", () => {
    expect(stepDisplayFormatFractionDigits("$#,##0.00", -1)).toBe("$#,##0.0");
    expect(stepDisplayFormatFractionDigits("$#,##0.00", 1)).toBe("$#,##0.000");
  });

  it("steps decimal places for scientific formats", () => {
    expect(stepDisplayFormatFractionDigits("0.00E+00", -1)).toBe("0.0E+00");
    expect(stepDisplayFormatFractionDigits("0.00E+00", 1)).toBe("0.000E+00");
  });

  it("formats custom date patterns", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(45293),
        { displayFormat: "yyyy-mm-dd" },
      ),
    ).toBe("2024-01-02");
  });

  it("formats quoted numeric literals around placeholder sections", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(12.5),
        { displayFormat: "\"USD \"0.00\" kg\"" },
      ),
    ).toBe("USD 12.50 kg");
  });

  it("formats literal and text sections from multi-section patterns", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(0),
        { displayFormat: "0.00;[Red]-0.00;\"zero\";\"text \"@" },
      ),
    ).toBe("zero");

    expect(
      formatCellScalarValue(
        "hello",
        { displayFormat: "0.00;[Red]-0.00;\"zero\";\"text \"@" },
      ),
    ).toBe("text hello");
  });

  it("steps decimal places across quoted numeric sections", () => {
    expect(stepDisplayFormatFractionDigits("\"USD \"0.00\" kg\"", -1)).toBe('"USD "0.0" kg"');
    expect(stepDisplayFormatFractionDigits("\"USD \"0.00\" kg\"", 1)).toBe('"USD "0.000" kg"');
  });

  it("formats variable and fixed denominator fractions", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1.25),
        { displayFormat: "# ?/?" },
      ),
    ).toBe("1 1/4");

    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1.5),
        { displayFormat: "# ?/8" },
      ),
    ).toBe("1 4/8");

    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1.25),
        { displayFormat: "?/?" },
      ),
    ).toBe("5/4");
  });

  it("formats bracketed currency tokens and comma scaling", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(1000.12),
        { displayFormat: "[$€-407]#,##0.00" },
      ),
    ).toBe("€1,000.12");

    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(12345),
        { displayFormat: "0.0," },
      ),
    ).toBe("12.3");
  });

  it("formats short meridiem tokens", () => {
    expect(
      formatCellScalarValue(
        numberBackend.fromNumber(39717.665972222225),
        { displayFormat: "h:mm A/P" },
      ),
    ).toBe("3:59 P");
  });

  it("resolves display-format colors from the selected section", () => {
    expect(getCellDisplayTextColor({
      input: "12.5",
      value: numberBackend.fromNumber(12.5),
      format: { displayFormat: "[Red]0.00" },
    })).toBe("#ff0000");

    expect(getCellDisplayTextColor({
      input: "hello",
      value: "hello",
      format: { displayFormat: "0.00;[Blue]-0.00;\"zero\";[Green]@" },
    })).toBe("#008000");
  });

  it("returns text and color together for combined display formatting", () => {
    expect(formatCellDisplay({
      input: "-12.5",
      value: numberBackend.fromNumber(-12.5),
      format: { displayFormat: "0.00;[Blue]-0.00" },
    })).toEqual({
      text: "-12.50",
      color: "#0000ff",
    });
  });
});

it.each([
  ["[Red]0%", 0.12, 100], ["0%;(0%)", -0.12, 100], ["0;0%;m/d/yyyy", 1, 1],
  ["0;0%;m/d/yyyy", -1, 100], ["0;0%;m/d/yyyy", 0, undefined],
  ["0%%", 0.12, 10000], ["0,%", 0.12, 0.1], ["0.00E+00%", 0.12, undefined], ["@", 45293, undefined],
] as const)("infers editor numeric scale from the selected section of %s at %s", (format, value, scale) => {
  expect(inferNumberInputScaleFromDisplayFormat(format, value)).toBe(scale);
});

it.each([['M/D/YY', 'Date'], ['M/D/YY H:MM', 'Date time'], ['m/d/yyyy', 'Custom']] as const)('labels regional code %s without case sensitivity', (code, label) => {
  expect(getDisplayFormatLabel(code)).toBe(label);
});
