import {expect, it} from "vitest";
import {formatCellDisplayValue, getCellTemporalKind, inferTemporalInputKindFromDisplayFormat} from "../display-format";
it.each(["en-US", "fr-FR"])("temporal sources render General without a date format in %s", locale => {
  const cell = {input: "2024-01-02", value: {kind: "number" as const, value: 45293}, source: {kind: "temporal" as const, temporalKind: "date" as const}};
  expect(formatCellDisplayValue(cell, locale)).toBe("45293");
  expect(formatCellDisplayValue({...cell, format: {displayFormat: "General"}}, locale)).toBe("45293");
  expect(formatCellDisplayValue({...cell, format: {displayFormat: "m/d/yy"}}, locale)).toBe(locale === "en-US" ? "1/2/2024" : "02/01/2024");
});

it("cell temporal kind selects numeric format sections and ignores nonnumeric values", () => {
  expect(getCellTemporalKind({value: {kind: "number", value: 0.5}, format: {displayFormat: "[<1]h:mm;m/d/yy"}})).toBe("time");
  expect(getCellTemporalKind({value: {kind: "number", value: 45293}, format: {displayFormat: "[<1]h:mm;m/d/yy"}})).toBe("date");
  expect(getCellTemporalKind({value: {kind: "number", value: 45293.5}, format: {displayFormat: "m/d/yy h:mm"}})).toBe("date-time");
  expect(getCellTemporalKind({value: "45293", format: {displayFormat: "m/d/yy"}})).toBeUndefined();
  expect(getCellTemporalKind({value: {kind: "number", value: 45293}})).toBeUndefined();
  expect(getCellTemporalKind(undefined)).toBeUndefined();
});

it.each(["[h]", "[hh]", "[m]", "[mm]", "[s]", "[h]:mm", "[h]:mm:ss", "[mm]:ss", "[h]:mm:ss.0", "[h]:mm;-[h]:mm"])(
  "elapsed format %s edits as time but can be classified as number", displayFormat => {
    expect(inferTemporalInputKindFromDisplayFormat(displayFormat, 0.5)).toBe("time");
    expect(inferTemporalInputKindFromDisplayFormat(displayFormat, -0.25)).toBe("time");
    expect(inferTemporalInputKindFromDisplayFormat(displayFormat, 0.5, {elapsed: "number"})).toBeUndefined();
    expect(getCellTemporalKind({value: {kind: "number", value: 0.5}, format: {displayFormat}}, {elapsed: "number"})).toBeUndefined();
  });
it.each(["[h]:mm yyyy-mm-dd", "[mm]:ss d", "yyyy [s]"])("elapsed format with calendar parts %s has no temporal input kind", displayFormat => {
  expect(inferTemporalInputKindFromDisplayFormat(displayFormat, 1.25)).toBeUndefined();
});
it("elapsed policy applies only to the selected duration section", () => {
  expect(inferTemporalInputKindFromDisplayFormat("[<1][h]:mm;m/d/yy", 0.5, {elapsed: "number"})).toBeUndefined();
  expect(inferTemporalInputKindFromDisplayFormat("[<1][h]:mm;m/d/yy", 45293, {elapsed: "number"})).toBe("date");
  expect(inferTemporalInputKindFromDisplayFormat("h:mm", 0.5, {elapsed: "number"})).toBe("time");
});

it("Excel probe's exact long-date format classifies serial 45366 as a date", () => {
  expect(getCellTemporalKind({value: {kind: "number", value: 45366}, format: {displayFormat: "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy"}})).toBe("date");
});
