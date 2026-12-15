import { describe, expect, it } from "vitest";
import {
  colToLetter,
  coordToLabel,
  isValidXlsxDefinedName,
  isValidXlsxTableName,
  labelToCoord,
  normalizeXlsxColor,
  normalizeXlsxTimestamp,
  normalizeXlsxUuid,
  translateXlsxFormulaReferences,
} from "../spreadsheet-primitives";

describe("standalone XLSX spreadsheet primitives", () => {
  it("converts A1 coordinates without a workbook-domain helper", () => {
    expect(colToLetter(16_383)).toBe("XFD");
    expect(coordToLabel({ row: 1_048_575, col: 16_383 })).toBe("XFD1048576");
    expect(labelToCoord("xFd1048576")).toEqual({ row: 1_048_575, col: 16_383 });
  });

  it("validates XLSX defined names and table names locally", () => {
    expect(isValidXlsxDefinedName("Revenue_2026")).toBe(true);
    expect(isValidXlsxDefinedName("A1")).toBe(false);
    expect(isValidXlsxDefinedName("R1C1")).toBe(false);
    expect(isValidXlsxTableName("Sales.Table_2026")).toBe(true);
    expect(isValidXlsxTableName("XFD1048576")).toBe(false);
  });

  it("translates shared-formula references without touching literals or structured refs", () => {
    expect(translateXlsxFormulaReferences(
      `=A1+$A$1+A$1+$A1+"A1"+'A1'!B2+Table1[A1]`,
      1,
      2,
    )).toBe(`=C2+$A$1+C$1+$A2+"A1"+'A1'!D3+Table1[A1]`);
    expect(translateXlsxFormulaReferences("=A1", -1, 0)).toBe("=#REF!");
    expect(translateXlsxFormulaReferences("=LOG10(A1)+S1!B2", 1, 2))
      .toBe("=LOG10(C2)+S1!D3");
  });

  it("translates shared-formula whole columns and rows along their own axis", () => {
    expect(translateXlsxFormulaReferences(
      `=SUMIF('Balance N'!A:A,"A:A",'Balance N'!$H:I)+SUM(2:$3)+SUM(B1:C2)+1.5`,
      4,
      1,
    )).toBe(`=SUMIF('Balance N'!B:B,"A:A",'Balance N'!$H:J)+SUM(6:$3)+SUM(C5:D6)+1.5`);
    expect(translateXlsxFormulaReferences("=SUM(A:A)+SUM(1:1)", -1, -1)).toBe("=SUM(#REF!)+SUM(#REF!)");
    expect(translateXlsxFormulaReferences("=SUM(XFD:XFD)", 0, 1)).toBe("=SUM(#REF!)");
  });

  it("normalizes format-level colors and threaded-comment identifiers", () => {
    expect(normalizeXlsxColor(" #AbC ")).toBe("#aabbcc");
    expect(normalizeXlsxUuid("{AAAAAAAA-AAAA-4AAA-8AAA-AAAAAAAAAAAA}"))
      .toBe("aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa");
    expect(normalizeXlsxTimestamp("2026-08-20T10:30:00+01:00"))
      .toBe("2026-08-20T09:30:00.000Z");
  });
});
