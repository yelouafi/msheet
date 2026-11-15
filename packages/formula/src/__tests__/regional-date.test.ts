import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {SpreadsheetError, ErrorType} from "@msheet/core/errors";
import {formatCellDisplay, formatCellScalarValue, getDisplayFormatLabel, inferTemporalInputKindFromDisplayFormat} from "../display-format";

const display = (serial: number, code: string, locale: string) =>
  formatCellScalarValue(numberBackend.fromNumber(serial), {displayFormat: code}, locale);

it("renders regional cell dates per locale without caching the resolved text under the code", () => {
  expect(display(45293, "m/d/yy", "en-US")).toBe("1/2/2024");
  expect(display(45293, "m/d/yy", "fr-FR")).toBe("02/01/2024");
  expect(display(45293, "m/d/yy", "en-US")).toBe("1/2/2024");
  expect(display(45293, "M/D/YY", "fr-FR")).toBe("02/01/2024");
  expect(display(45293, "m/d/yyyy", "en-US")).toBe("1/2/2024");
  expect(display(45293, "m/d/yyyy", "fr-FR")).toBe("1/2/2024");
  expect(getDisplayFormatLabel("m/d/yy")).toBe("Date");
  expect(getDisplayFormatLabel("d/m/yyyy")).toBe("Custom");
});

it.each([
  ["en-US", "1/2/2024 13:30", "1/2/2024 23:59", "1/3/2024", "1/3/2024 0:00"],
  ["fr-FR", "02/01/2024 13:30", "02/01/2024 23:59", "03/01/2024", "03/01/2024 0:00"],
])("rounds both regional date-time parts to the same second in %s", (locale, afternoon, late, nextDate, midnight) => {
  expect(display(45293.5625, "m/d/yy h:mm", locale)).toBe(afternoon);
  expect(display(45293.99999, "m/d/yy h:mm", locale)).toBe(late);
  expect(display(45293.999995, "m/d/yy", locale)).toBe(nextDate);
  expect(display(45293.999995, "m/d/yy h:mm", locale)).toBe(midnight);
  expect(display(45293.5625, "M/D/YY H:MM", locale)).toBe(afternoon);
});

it("uses regional order even outside Excel's date range and preserves nonnumeric values", () => {
  expect(display(-1, "m/d/yy", "en-US")).toBe("12/30/1899");
  expect(display(3000000, "m/d/yy", "en-US")).toBe("9/19/10113");
  expect(display(-1, "m/d/yy", "fr-FR")).toBe("30/12/1899");
  expect(display(3000000, "m/d/yy", "fr-FR")).toBe("19/09/10113");
  expect(formatCellScalarValue("unchanged", {displayFormat: "m/d/yy"}, "fr-FR")).toBe("unchanged");
  expect(formatCellScalarValue(new SpreadsheetError(ErrorType.DIV0), {displayFormat: "m/d/yy"}, "fr-FR")).toBe("#DIV/0!");
  expect(formatCellScalarValue(null, {displayFormat: "m/d/yy"}, "fr-FR")).toBe("");
});

it("threads date order through cell and scalar display while text mode stays literal", () => {
  const cell = {input: "45293", value: numberBackend.fromNumber(45293), format: {displayFormat: "m/d/yy"}};
  expect(formatCellDisplay(cell, "en-US", "ymd")).toEqual({text: "2024/01/02"});
  expect(formatCellScalarValue(cell.value, cell.format, "en-US", "", "", "cell", "dmy")).toBe("2/1/2024");
  expect(formatCellScalarValue(cell.value, cell.format, "fr-FR", "", "", "text")).toBe("1/2/24");
  expect(inferTemporalInputKindFromDisplayFormat("m/d/yy", 45293)).toBe("date");
  expect(inferTemporalInputKindFromDisplayFormat("m/d/yy h:mm", 45293.5625)).toBe("date-time");
});

it.each([
  [1000000000, "m/d/yy", "NaN/NaN/NaN"],
  [-1000000000, "m/d/yy", "NaN/NaN/NaN"],
  [1000000000, "m/d/yy h:mm", "NaN/NaN/NaN 0:00"],
  [-1000000000, "m/d/yy h:mm", "NaN/NaN/NaN 0:00"],
  [100025569.5, "m/d/yy", "9/13/60"],
  [100025569.5, "m/d/yy h:mm", "9/13/60 12:00"],
] as const)("falls back to literal display outside JS Date range: %s %s", (serial, code, text) => {
  const value = numberBackend.fromNumber(serial), format = {displayFormat: code};
  expect(formatCellScalarValue(value, format, "fr-FR", "", "", "text")).toBe(text);
  for (const order of ["browser", "dmy", "ymd"] as const) {
    expect(formatCellScalarValue(value, format, "fr-FR", "", "", "cell", order)).toBe(text);
    expect(formatCellDisplay({input: String(serial), value, format}, "fr-FR", order)).toEqual({text});
  }
});

it.each([
  ["dmy", "2/1/2024 13:30", "3/1/2024 0:00"],
  ["ymd", "2024/01/02 13:30", "2024/01/03 0:00"],
] as const)("renders built-in 22 with %s order and midnight carry in both cell APIs", (order, afternoon, midnight) => {
  const format = {displayFormat: "m/d/yy h:mm"};
  for (const [serial, text] of [[45293.5625, afternoon], [45293.999995, midnight]] as const) {
    const value = numberBackend.fromNumber(serial);
    expect(formatCellScalarValue(value, format, "en-US", "", "", "cell", order)).toBe(text);
    expect(formatCellDisplay({input: String(serial), value, format}, "en-US", order)).toEqual({text});
  }
});
