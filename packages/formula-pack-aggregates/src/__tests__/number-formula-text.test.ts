import {it} from "vitest";
import {runAuditCase} from "./harness";

it.each([
 ['COUNTIF(A1:A5,"<"&1E-7)', 3],
 ['COUNTIF(A1:A5,"<"&1.5E-19)', 2],
 ['COUNTIF(A1:A5,"="&1.23456789012345E-05)', 1],
] as const)("parses Excel shaped criteria over number cells: %s", (formula, expected) => {
 runAuditCase({formula, grid: [[0], [1E-20], [1E-8], [1E-7], [1.23456789012345E-05]], expected});
});
it("keeps the loc15 mixed text/number criterion at zero matches", () => {
 runAuditCase({formula: 'COUNTIF(A1:A3,"<"&1E-7)', grid: [["0.00000001"], [1E20], [1E-7]], expected: 0});
});
it.each([
 ['COUNTIF(A1:A3,"1E+20")', 1], ['COUNTIF(A1:A3,"0.0000001")', 1],
 ['COUNTIF(A1:A3,1E20)', 1], ['COUNTIF(A1:A3,1E-7)', 1],
] as const)("compares numeric criteria and text using formula text: %s", (formula, expected) => {
 runAuditCase({formula, grid: [[1E20], [1E-7], [2]], expected});
});
