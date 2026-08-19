import { describe, expect, it } from "vitest";
import {
  normalizeSpreadsheetFormula,
  serializeSpreadsheetFormula,
} from "../spreadsheetml-formulas";

describe("SpreadsheetML formula vocabulary", () => {
  it("adds OOXML compatibility prefixes only to function calls", () => {
    expect(serializeSpreadsheetFormula(
      `SEQUENCE(2)&FILTER(A1:A2,A1:A2>0)&"SEQUENCE("&'SEQUENCE('!A1&Table1[SEQUENCE(]`,
    )).toBe(
      `_xlfn.SEQUENCE(2)&_xlfn._xlws.FILTER(A1:A2,A1:A2>0)&"SEQUENCE("&'SEQUENCE('!A1&Table1[SEQUENCE(]`,
    );
  });

  it("normalizes prefixed calls without changing literals or quoted names", () => {
    expect(normalizeSpreadsheetFormula(
      `_xlfn.SEQUENCE(2)&_xlfn._xlws.FILTER(A1:A2,A1:A2>0)&"_xlfn.SEQUENCE("&'_xlfn.SEQUENCE('!A1`,
    )).toBe(
      `SEQUENCE(2)&FILTER(A1:A2,A1:A2>0)&"_xlfn.SEQUENCE("&'_xlfn.SEQUENCE('!A1`,
    );
  });
});
