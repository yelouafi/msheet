import {it} from "vitest";
import {runAuditCase, approx} from "./harness";

for (const context of [
  {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","},
  {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: "."},
]) {
  it(`${context.locale} loc19 STDEV skips range text and includes the direct number`, () =>
    runAuditCase({formula: "STDEV(A1:A3,1)", context,
      grid: [["2,5"], ["2.5"], [2.5]], expected: approx(1.06066017, 8)}));
}
