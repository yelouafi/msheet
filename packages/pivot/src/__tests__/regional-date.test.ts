import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {formatPivotMemberValue} from "../member-display";

it("threads explicit date order to regional pivot member display", () => {
  const field = {id: "date", name: "Date", kind: "date" as const, displayFormat: "m/d/yy"};
  const value = numberBackend.fromNumber(45293);
  expect(formatPivotMemberValue(value, numberBackend, field, {locale: "en-US", dateOrderPreference: "dmy"})).toBe("2/1/2024");
  expect(formatPivotMemberValue(value, numberBackend, field, {locale: "fr-FR"})).toBe("02/01/2024");
});
