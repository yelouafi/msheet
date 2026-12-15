import { expect, it } from "vitest";
import { rewriteStructuralFormulaReferences } from "../features/structural-formula-references";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const rewrite = (input: string, splice: AxisSplice, axis: "row" | "col" = "row", host = "Data") =>
  rewriteStructuralFormulaReferences(input, host, "Data", axis, splice, budget());

it("shifts worksheet references beyond the materialized grid", () => {
  const splice = new AxisSplice("insert", 10, 1, 2);
  expect(rewrite('= A1 + $A$2 + A100 + Other!A2 + "A2"', splice)).toBe('= A1 + $A$4 + A102 + Other!A2 + "A2"');
  expect(rewrite("=Data!$B2+A2", splice, "row", "Other")).toBe("=Data!$B4+A2");
  expect(rewrite("=$B$2+B2+A2", splice, "col")).toBe("=$D$2+D2+A2");
});

it("shrinks deleted ranges and invalidates only references with no surviving cells", () => {
  const splice = new AxisSplice("delete", 10, 1, 2);
  expect(rewrite("=SUM($A$1:A5)+A2+SUM(A2:A3)+SUM(A5:$A$1)", splice))
    .toBe("=SUM($A$1:A3)+#REF!+SUM(#REF!)+SUM(A3:$A$1)");
  expect(rewrite("=SUM(Data!A2:Data!A5)", splice, "row", "Other")).toBe("=SUM(Data!A2:Data!A3)");
  expect(rewrite("=SUM(Data!A2:Data!A3)", splice)).toBe("=SUM(#REF!)");
});

it("expands interior insertions and preserves endpoint direction and qualifier spelling", () => {
  const splice = new AxisSplice("insert", 10, 2, 2);
  expect(rewrite("=SUM('Data'!$A$1 : 'DATA'!A4)+SUM(A4:A1)", splice))
    .toBe("=SUM('Data'!$A$1 : 'DATA'!A6)+SUM(A6:A1)");
  expect(rewrite("=SUM(A3:A4)+SUM(A1:A2)", splice)).toBe("=SUM(A5:A6)+SUM(A1:A2)");
});

it("preserves mixed-sheet ranges, rejects dynamic ranges and bounds syntax work", () => {
  const splice = new AxisSplice("insert", 10, 1, 1);
  expect(rewrite("=SUM(Data!A1:Other!A3)+Data!B2", splice)).toBe("=SUM(Data!A1:Other!A3)+Data!B3");
  expect(() => rewrite("=SUM(A1:INDEX(A1:A5,2))", splice)).toThrow("unproven");
  expect(() => rewriteStructuralFormulaReferences("=A1+A2", "Data", "Data", "row", splice, budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
  expect(() => rewriteStructuralFormulaReferences("=A1+A2", "Data", "Data", "row", splice, budget({maxDependencyEdges: 1}))).toThrow("Calculation limit");
});

it("bounds explicit references at the true worksheet limits and preserves directional anchors", () => {
  const splice = new AxisSplice("insert", 100, 4, 1);
  expect(rewrite("=SUM($A$1:A200)+A150+SUM(A$200:$A1)", splice))
    .toBe("=SUM($A$1:A201)+A151+SUM(A$201:$A1)");
  expect(rewrite("=SUM(A1:A1048576)+A1048576", splice)).toBe("=SUM(A1:A1048576)+#REF!");
  expect(rewrite("=SUM(A1:AZ1)+AX1+SUM(AZ$1:$A1)", splice, "col"))
    .toBe("=SUM(A1:BA1)+AY1+SUM(BA$1:$A1)");
  expect(rewrite("=SUM(A1:XFD1)+XFD1", splice, "col")).toBe("=SUM(A1:XFD1)+#REF!");
  expect(rewrite("=SUM(A1:A200)+A150", new AxisSplice("delete", 100, 4, 1)))
    .toBe("=SUM(A1:A199)+A149");
  expect(rewrite("=SUM(A:A)+SUM(1:1)", splice)).toBe("=SUM(A:A)+SUM(1:1)");
});
