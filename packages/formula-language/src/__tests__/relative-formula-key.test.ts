import {expect, it} from "vitest";
import {relativeFormulaKey} from "../reference-transform";
it("keys signed relative endpoints without losing absolute coordinates or literal syntax", () => {
  expect(relativeFormulaKey('=A1+$B2+C$3+$D$4+"A1"', {row: 1, col: 2}))
    .toBe('["=A1+$B1+A$3+$D$4+\\"A1\\"",[[-1,-2,false,false],[-1,-2,false,false],[0,1,false,true],[0,1,false,true],[2,0,true,false],[2,0,true,false],[3,3,true,true],[3,3,true,true]]]');
  expect(relativeFormulaKey("=C2>5", {row: 0, col: 2})).toBe(relativeFormulaKey("=E7>5", {row: 5, col: 4}));
  expect(relativeFormulaKey("=$C2>5", {row: 0, col: 2})).not.toBe(relativeFormulaKey("=$E7>5", {row: 5, col: 4}));
  expect(relativeFormulaKey("=#REF!>5", {row: 0, col: 2})).not.toBe(relativeFormulaKey("=C2>5", {row: 0, col: 2}));
});
it("keys whole axes, repeated qualifiers and mixed-sheet endpoints relatively", () => {
  for (const [left, right] of [
    ["=SUM(C:C,$5:$7)", "=SUM(E:E,$5:$7)"],
    ["=SUM(S!C2:S!D3)", "=SUM(S!E7:S!F8)"],
    ["=SUM(S!C2:T!D3)", "=SUM(S!E7:T!F8)"],
  ]) expect(relativeFormulaKey(left, {row: 0, col: 2})).toBe(relativeFormulaKey(right, {row: 5, col: 4}));
});
