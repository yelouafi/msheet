import {expect, it} from "vitest";
import {hasPartialFormulaRangeReferenceForMove, rewriteFormulaReferencesForMove} from "../reference-transform";
import {labelToCoord} from "@msheet/core/cell-address";
const point = (address: string) => labelToCoord(address)!;
const options = (from: string, to: string, end = from) => ({sourceSheetName: "Orders", targetSheetName: "Orders",
  referenceHostSheetName: "Orders", outputHostSheetName: "Orders", sourceStart: point(from), sourceEnd: point(end), targetStart: point(to)});
// Native Excel 16.114 cut/paste + full rebuild, 2026-10-20. Numeric results are
// separately pinned at runtime; these are literal rewritten reference oracles.
it.each([
  ["A1", "A3", "A1", "=SUM(A1:A5)", "=SUM(A2:A5)"],
  ["A5", "A2", "A5", "=SUM(A1:A5)", "=SUM(A1:A4)"],
  ["A1", "C1", "A1", "=SUM(A1:D1)", "=SUM(B1:D1)"],
  ["C1", "A1", "C1", "=SUM(A1:C1)", "=SUM(A1:B1)"],
  ["F2", "F4", "H2", "=SUM($H$2:$H$62)", "=SUM($H$3:$H$62)"],
  ["A1", "A3", "B1", "=SUM(A1:B5)", "=SUM(A2:B5)"],
])("rewrites the verified edge %s:%s → %s", (from, to, end, input, expected) => {
  const move = options(from, to, end);
  expect(hasPartialFormulaRangeReferenceForMove(input, move)).toBe(false);
  expect(rewriteFormulaReferencesForMove(input, move)).toBe(expected);
});
it("rewrites qualified and repeated-qualified owners on another sheet with anchors", () => {
  const move = {...options("F2", "F4", "H2"), referenceHostSheetName: "Rates", outputHostSheetName: "Rates"};
  expect(rewriteFormulaReferencesForMove("=SUM(Orders!$H$2:Orders!$H$62)+Orders!H2+Orders!H4", move))
    .toBe("=SUM(Orders!$H$3:$H$62)+Orders!H4+#REF!");
  expect(rewriteFormulaReferencesForMove("=SUM(Orders!H2:H62)", move)).toBe("=SUM(Orders!H3:H62)");
});
it("follows source first and invalidates overwritten single and whole-range destinations", () => {
  expect(rewriteFormulaReferencesForMove("=A1+A3+SUM(A3:B3)+SUM(A3:A5)", options("A1", "A3", "B1")))
    .toBe("=A3+#REF!+SUM(#REF!)+SUM(A3:A5)");
  expect(rewriteFormulaReferencesForMove("=A1+A2+A3+SUM(A1:A2)", options("A1", "A2", "A2")))
    .toBe("=A2+A3+#REF!+SUM(A2:A3)");
});
it.each([
  ["A1", "E1", "A1", "=SUM(A1:A5)"], // outside: Excel retains range, deferred here
  ["A2", "A3", "A2", "=SUM(A1:A5)"], // interior
  ["A1", "A2", "A2", "=SUM(A1:A5)"], // partial source overlap
  ["A1", "A2", "A2", "=SUM(A3:A5)"], // destination-only partial overlap
  ["A1", "A3", "A1", "=SUM(A5:A1)"], // reversed partial
  ["A1", "A3", "A1", "=A1:INDEX(A1:A5,3)"],
  ["A1", "A3", "A1", "=Orders!A1:Rates!A5"],
])("rejects unsupported %s:%s → %s geometry", (from, to, end, input) => {
  const move = options(from, to, end);
  expect(hasPartialFormulaRangeReferenceForMove(input, move)).toBe(true);
  expect(rewriteFormulaReferencesForMove(input, move)).toBe(input);
});
it("keeps cross-sheet partial moves rejected and checks destination-sheet dynamic ranges", () => {
  const move = {...options("A1", "A3"), targetSheetName: "Rates"};
  expect(hasPartialFormulaRangeReferenceForMove("=SUM(A1:A5)", move)).toBe(true);
  expect(hasPartialFormulaRangeReferenceForMove("=Rates!A3:INDEX(Rates!A3:A5,2)", move)).toBe(true);
});
