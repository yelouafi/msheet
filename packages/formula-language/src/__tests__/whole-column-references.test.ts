import {expect, it} from "vitest";
import {labelToCoord} from "@msheet/core/cell-address";
import {hasPartialFormulaRangeReferenceForMove, rewriteFormulaReferenceCoordinates, rewriteFormulaReferencesForMove,
  translateFormulaReferences} from "../reference-transform";
import {invalidateSheetRefsInFormula, renameSheetRefsInFormula} from "../sheet-names";
import {extractFormulaRefs} from "../ref-highlight";

const formula = `=SUMIF('Balance N'!A:A,"A:A",'Balance N'!$H:I)+SUM(B:B)`;

it("translates relative whole columns by the column offset only, and breaks them past the grid", () => {
  expect(translateFormulaReferences(formula, 7, 2)).toBe(`=SUMIF('Balance N'!C:C,"A:A",'Balance N'!$H:K)+SUM(D:D)`);
  expect(translateFormulaReferences(formula, 5, 0)).toBe(formula);
  expect(translateFormulaReferences("=SUM($A:$A)+SUM(S!A:B)", 0, -1)).toBe("=SUM($A:$A)+SUM(#REF!)");
  expect(translateFormulaReferences("=SUM(XFC:XFD)", 0, 1)).toBe("=SUM(#REF!)");
});

it("passes whole columns to the coordinate mapper as every row and keeps the row syntax", () => {
  const seen: unknown[] = [];
  const shiftColumns = (by: number) => rewriteFormulaReferenceCoordinates(formula, {hostSheetName: "Host", targetSheetName: null,
    mapRange(start, end, anchors) {
      seen.push({start, end, wholeColumns: anchors.wholeColumns, absCol: [anchors.start.absCol, anchors.end.absCol]});
      // A row splice result: rows move, which whole columns must ignore.
      return {start: {row: start.row + 3, col: start.col + by}, end: {row: end.row - 2, col: end.col + by}};
    }});
  expect(shiftColumns(0)).toBe(formula);
  expect(seen[0]).toEqual({start: {row: 0, col: 0}, end: {row: 1048575, col: 0}, wholeColumns: true, absCol: [false, false]});
  expect(shiftColumns(1)).toBe(`=SUMIF('Balance N'!B:B,"A:A",'Balance N'!$I:J)+SUM(C:C)`);
  const options = {hostSheetName: "S", targetSheetName: "S"};
  expect(rewriteFormulaReferenceCoordinates("=SUM(S!A:B)+1", {...options, mapRange: () => null})).toBe("=SUM(#REF!)+1");
  expect(rewriteFormulaReferenceCoordinates("=SUM(A:B)", {...options, mapRange: (start, end) => ({start, end: {...end, col: 16384}})})).toBe("=SUM(#REF!)");
  expect(() => rewriteFormulaReferenceCoordinates("=SUM(A:B)", {...options, mapRange: (start, end) => ({areas: [{start, end}, {start, end}]})}))
    .toThrow("union");
  expect(rewriteFormulaReferenceCoordinates("=SUM(Other!A:A)", {...options, mapRange: () => null})).toBe("=SUM(Other!A:A)");
});

it("leaves whole columns unchanged by cell moves", () => {
  const point = (address: string) => labelToCoord(address)!;
  const move = {sourceSheetName: "S", targetSheetName: "S", referenceHostSheetName: "S", outputHostSheetName: "S",
    sourceStart: point("A2"), sourceEnd: point("A5"), targetStart: point("C2")};
  expect(hasPartialFormulaRangeReferenceForMove("=SUM(A:A)+S!A2", move)).toBe(false);
  expect(rewriteFormulaReferencesForMove("=SUM(A:A)+S!A2", move)).toBe("=SUM(A:A)+C2");
});

it("renames and invalidates sheet-qualified whole columns", () => {
  expect(renameSheetRefsInFormula(formula, "Balance N", "BN")).toBe(`=SUMIF(BN!A:A,"A:A",BN!$H:I)+SUM(B:B)`);
  expect(invalidateSheetRefsInFormula(formula, "Balance N")).toBe(`=SUMIF(#REF!,"A:A",#REF!)+SUM(B:B)`);
});

it("highlights whole columns as one compact reference", () => {
  expect(extractFormulaRefs("=SUM(S!B:$A)", {compactRanges: true}).map(ref => ({...ref, color: undefined}))).toMatchObject([
    {sheet: "S", start: 5, end: 11, cells: [{row: 0, col: 0}, {row: 1048575, col: 1}]}]);
});

it("treats whole rows symmetrically: rows move, columns never do", () => {
  const rows = `=SUM('Q S'!2:3)+SUM($1:1)`;
  expect(translateFormulaReferences(rows, 2, 5)).toBe(`=SUM('Q S'!4:5)+SUM($1:3)`);
  expect(translateFormulaReferences("=SUM(1:1)", -1, 0)).toBe("=SUM(#REF!)");
  expect(rewriteFormulaReferenceCoordinates(rows, {hostSheetName: "Host", targetSheetName: null, mapRange(start, end, anchors) {
    expect([anchors.wholeRows, anchors.wholeColumns, start.col, end.col]).toEqual([true, undefined, 0, 16383]);
    return {start: {row: start.row + 1, col: start.col + 4}, end: {row: end.row + 1, col: end.col - 3}};
  }})).toBe(`=SUM('Q S'!3:4)+SUM($2:2)`);
  expect(invalidateSheetRefsInFormula(rows, "Q S")).toBe("=SUM(#REF!)+SUM($1:1)");
  expect(extractFormulaRefs("=SUM(2:3)", {compactRanges: true})[0].cells).toEqual([{row: 1, col: 0}, {row: 2, col: 16383}]);
});
