import {expect, it} from "vitest";
import {copyCellContent} from "../features/copy-cell-content";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const copy = (formula: string, row = 2, col = 1) => copyCellContent({kind: "formula", formula}, {row: 0, col: 0}, {row, col}, "Source", budget());
it("translates relative endpoints while preserving anchors, qualifiers, text and structured references", () => {
  expect(copy('= A1 + $B$2 + C$3 + $D4 + SUM(\'Sales Data\'!A1:B2) + "A1" + Sales[A1]')).toEqual({
    kind: "formula", formula: '= B3 + $B$2 + D$3 + $D6 + SUM(\'Sales Data\'!B3:C4) + "A1" + Sales[A1]',
  });
  expect(copy("='Sales Data'!A1:'Sales Data'!$B$2")).toEqual({kind: "formula", formula: "='Sales Data'!B3:'Sales Data'!$B$2"});
});
it("invalidates complete ranges when an endpoint translates outside valid coordinates", () => {
  const result = copyCellContent({kind: "formula", formula: "=A1:B2+$C$3+D4"}, {row: 2, col: 2}, {row: 0, col: 0}, "Source", budget());
  expect(result).toEqual({kind: "formula", formula: "=#REF!+$C$3+B2"});
  expect(copy("=B1", 0, Number.MAX_SAFE_INTEGER - 1)).toEqual({kind: "formula", formula: "=#REF!"});
});
it("retains literal source metadata and never interprets formula-looking literal text", () => {
  const content = {kind: "literal" as const, input: "'=A1", value: "=A1"};
  const result = copyCellContent(content, {row: 0, col: 0}, {row: 2, col: 2}, "Source", budget());
  content.input = "changed";
  expect(result).toEqual({kind: "literal", input: "'=A1", value: "=A1"});
  expect(Object.isFrozen(result)).toBe(true);
});
it("rejects invalid coordinates and reserves work before translating formulas", () => {
  expect(() => copy("=A1", NaN, 0)).toThrow("coordinates");
  expect(() => copyCellContent({kind: "formula", formula: "=A1"}, {row: 0, col: 0}, {row: 1, col: 1}, "Source",
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow();
});
