import {expect, it} from "vitest";
import {formatCellDisplayValue, getCellTemporalKind} from "../display-format";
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
