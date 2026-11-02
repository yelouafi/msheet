import { it } from "vitest";
import { runAuditCase } from "../harness";

// Excel 16.114.1 on macOS, probed 2026-11-02 (scripts/excel-probe.mjs): A1:A3 = a, b, c; B1:B4 = 1, 2, 3, 40;
// everything below is blank. Approximate lookups pass over blanks; wildcards never match a blank.
const grid = [["a", 1], ["b", 2], ["c", 3], [null, 40], [null, null], [null, null], [null, null], [null, null], [null, null], [null, null]];
it.each([
  ['=MATCH("z",A1:A5,1)', 3], ['=MATCH("z",A1:A10)', 3], ["=MATCH(50,B1:B10,1)", 4],
  ['=VLOOKUP("z",A1:B10,2)', 3], ['=VLOOKUP("z",A1:B10,2,TRUE)', 3], ['=VLOOKUP("*",A1:B10,2,FALSE)', 1],
  ['=MATCH("*",A1:A5,0)', 1], ['=XLOOKUP("*",A1:A10,B1:B10,"nf",2,-1)', 3], ['=XLOOKUP("z",A1:A10,B1:B10,"nf",-1)', 3],
  ['=XLOOKUP(50,B1:B10,B1:B10,"nf",-1,2)', 40],
] as const)("%s matches Excel", (formula, expected) => runAuditCase({ formula, grid: grid.map(row => [...row]), expected }));

it("does not let a wildcard match the blank cells before the first text", () =>
  runAuditCase({ formula: '=MATCH("*",A1:A4,0)', grid: [[null], [null], ["x"], [null]], expected: 3 }));

// Excel 16.114.1, probed 2026-11-02: a formula's "" result is text, not an empty cell.
it.each([['=MATCH("*",A1:A2,0)', 1], ['=MATCH("z",A1:A2,1)', 2], ['=MATCH("a",A1:A2,1)', 1], ['=VLOOKUP("*",A1:B2,2,FALSE)', 1],
  ['=XLOOKUP("*",A1:A2,B1:B2,"nf",2)', 1]] as const)("%s treats an empty-string result as text like Excel", (formula, expected) =>
  runAuditCase({ formula, cells: { "0,0": "", "1,0": "b", "0,1": 1, "1,1": 2 }, expected }));
