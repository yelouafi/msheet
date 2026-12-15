import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {coerceScalarToNumeric, resolveValueConversion} from "../../coercion";

it.each([
  [-480, 46054, 46055, 46387], [60, 46419, 46420, 46752],
] as const)("formula coercion takes the partial-date year from offset %i", (timeZoneOffsetMinutes, value, nextDay, yearEnd) => {
  const ctx = {conversion: resolveValueConversion({locale: "fr-FR"}, numberBackend),
    clock: {time: 1798763400000, timeZoneOffsetMinutes}};
  expect(["1/2", "1-Feb", "2-2", "31/12"].map(text => coerceScalarToNumeric(text, ctx))).toEqual([
    {kind: "number", value}, {kind: "number", value},
    {kind: "number", value: nextDay},
    {kind: "number", value: yearEnd},
  ]);
});
