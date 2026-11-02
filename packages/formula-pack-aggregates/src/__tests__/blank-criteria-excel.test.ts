import { it } from "vitest";
import { runAuditCase } from "./harness";

// Excel 16.114.1 on macOS, probed 2026-11-02 (scripts/excel-probe.mjs). A1:A3 = a, b, c; B1:B4 = 1, 2, 3, 40;
// C1:C3 = 1, 0, -2; the rest of rows 1..6 blank. A blank matches only "", "=" and a "<>" with an operand.
const grid = [["a", 1, 1], ["b", 2, 0], ["c", 3, -2], [null, 40, null], [null, null, null], [null, null, null]];
it.each([
  ['=COUNTIF(A1:A5,"*")', 3], ['=COUNTIF(A1:A5,"")', 2], ['=COUNTIF(A1:A5,"<>")', 3], ['=COUNTIF(A1:A5,"<>x")', 5],
  ['=COUNTIF(A1:A5,"=")', 2], ["=COUNTIF(C1:C6,0)", 1], ['=COUNTIF(C1:C6,"<5")', 3], ['=COUNTIF(C1:C6,"=0")', 1],
  ['=COUNTIF(C1:C6,"<>0")', 5], ['=COUNTIF(A1:A5,"<5")', 0], ['=COUNTIF(A1:A5,"<z")', 3], ['=SUMIF(A1:A5,"*",B1:B5)', 6],
  ['=SUMIF(A1:A5,"<5",B1:B5)', 0], ["=SUMIF(C1:C6,0,B1:B6)", 2], ['=COUNTIFS(A1:A5,"",B1:B5,"<5")', 0],
  ['=AVERAGEIFS(B1:B5,A1:A5,"")', 40], ['=AVERAGEIF(C1:C6,"<5",B1:B6)', 2], ['=COUNTIF(C1:C6,"?")', 0], ['=COUNTIF(C1:C6,"<>*")', 6],
] as const)("%s matches Excel", (formula, expected) => runAuditCase({ formula, grid: grid.map(row => [...row]), expected }));
