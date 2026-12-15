import {it} from "vitest";
import {runAuditCase} from "./harness";

it.each([
  ["7", "*-0", "7"], ["1235", "*-0", "1235"], ['"abc"', "@*.", "abc"],
  ["1234.5", String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`, " 1,234.50   "],
  ["-1234.5", String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`, "-1,234.50   "],
] as const)("TEXT drops the fill character and padding for %s / %s", (value, format, expected) => {
  runAuditCase({formula: `=TEXT(${value},A1)`, cells: {"0,0": format}, expected,
    context: {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","}});
});
