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

it.each([
  ["SUM(A1#)", "SUM(_xlfn.ANCHORARRAY(A1))", "SUM((A1)#)"],
  ["-A1#%", "-_xlfn.ANCHORARRAY(A1)%", "-(A1)#%"],
  ["SUM('Spill Source'!$A$1#)", "SUM(_xlfn.ANCHORARRAY('Spill Source'!$A$1))", "SUM(('Spill Source'!$A$1)#)"],
  ["LET(x,A1,SUM(x#))", "_xlfn.LET(_xlpm.x,A1,SUM(_xlfn.ANCHORARRAY(_xlpm.x)))", "LET(x,A1,SUM((x)#))"],
  ["SUM(IF(TRUE,A1,A2)#)", "SUM(_xlfn.ANCHORARRAY(IF(TRUE,A1,A2)))", "SUM((IF(TRUE,A1,A2))#)"],
  ["SUM(A1#:A3)", "SUM(_xlfn.ANCHORARRAY(A1):A3)", "SUM((A1)#:A3)"],
  ["SUM(A1:A2#)", "SUM(_xlfn.ANCHORARRAY(A1:A2))", "SUM((A1:A2)#)"],
  ["SUM(A1:A2:A4#)", "SUM(A1:A2:_xlfn.ANCHORARRAY(A4))", "SUM(A1:A2:(A4)#)"],
  ["SUM(A1#:A4#)", "SUM(_xlfn.ANCHORARRAY(A1):_xlfn.ANCHORARRAY(A4))", "SUM((A1)#:(A4)#)"],
  ["SUM(LAMBDA(x,x)(A1)#)", "SUM(_xlfn.ANCHORARRAY(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1)))", "SUM((LAMBDA(x,x)(A1))#)"],
  ["SUM(A1##)", "SUM(_xlfn.ANCHORARRAY(_xlfn.ANCHORARRAY(A1)))", "SUM(((A1)#)#)"],
])("encodes live spill references using Excel 16.114 saved syntax: %s", (source, xml, normalized) => {
  expect(serializeSpreadsheetFormula(source)).toBe(xml);
  expect(normalizeSpreadsheetFormula(xml)).toBe(normalized);
});

it("does not rewrite spill-looking quoted data, columns, errors or qualified function-shaped names", () => {
  const source = `"A1# _xlfn.ANCHORARRAY(A1)"&'A1#'!A1&Table1[Amount'#]&IFERROR(A1#,#REF!)`;
  const xml = `"A1# _xlfn.ANCHORARRAY(A1)"&'A1#'!A1&Table1[Amount'#]&IFERROR(_xlfn.ANCHORARRAY(A1),#REF!)`;
  expect(serializeSpreadsheetFormula(source)).toBe(xml);
  expect(normalizeSpreadsheetFormula("ANCHORARRAY(2)")).toBe("ANCHORARRAY(2)");
  expect(normalizeSpreadsheetFormula(`'ANCHORARRAY'!A1+ANCHORARRAY!A2`)).toBe(`'ANCHORARRAY'!A1+ANCHORARRAY!A2`);
});

it.each(["#n/a", "#ref!", "#div/0!", "#value!", "#name?", "#num!", "#null!", "#GETTING_DATA", "#FIELD!", "#CONNECT!", "#getting_data"])("keeps error literals distinct from the spill operator: %s", error => {
  expect(serializeSpreadsheetFormula(`IFERROR(A1#,${error})`)).toBe(`IFERROR(_xlfn.ANCHORARRAY(A1),${error})`);
  expect(normalizeSpreadsheetFormula(`IFERROR(_xlfn.ANCHORARRAY(A1),${error})`)).toBe(`IFERROR((A1)#,${error})`);
});

it.each([
  ['@A1:A3', '_xlfn.SINGLE(A1:A3)', '(@(A1:A3))'],
  ['-@A1#%', '-_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))%', '-(@((A1)#))%'],
  ['@-A1:A3%', '_xlfn.SINGLE(-A1:A3)%', '(@(-A1:A3))%'],
  ['@A1:A3^2', '_xlfn.SINGLE(A1:A3)^2', '(@(A1:A3))^2'],
  ['@A1#:A4#', '_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1):_xlfn.ANCHORARRAY(A4))', '(@((A1)#:(A4)#))'],
  ['SUM((@A1:A3):B3)', 'SUM((_xlfn.SINGLE(A1:A3)):B3)', 'SUM(((@(A1:A3))):B3)'],
  ['@@A1:A3', '_xlfn.SINGLE(_xlfn.SINGLE(A1:A3))', '(@((@(A1:A3))))'],
  ['@LAMBDA(x,x)(A1:A3)', '_xlfn.SINGLE(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1:A3))', '(@(LAMBDA(x,x)(A1:A3)))'],
  ["@'At@Sheet'!$A$1#", "_xlfn.SINGLE(_xlfn.ANCHORARRAY('At@Sheet'!$A$1))", "(@(('At@Sheet'!$A$1)#))"],
  ['LET(x,A1:A3,@x)', '_xlfn.LET(_xlpm.x,A1:A3,_xlfn.SINGLE(_xlpm.x))', 'LET(x,A1:A3,(@(x)))'],
  ['@SEQUENCE(3,2)', '_xlfn.SINGLE(_xlfn.SEQUENCE(3,2))', '(@(SEQUENCE(3,2)))'],
  ['@{1,2;3,4}', '_xlfn.SINGLE({1,2;3,4})', '(@({1,2;3,4}))'],
])('encodes explicit implicit intersection with Excel SINGLE syntax: %s', (source, xml, normalized) => {
  expect(serializeSpreadsheetFormula(source)).toBe(xml);
  expect(normalizeSpreadsheetFormula(xml)).toBe(normalized);
});
it('preserves structured @, quoted data, errors and user callable SINGLE names', () => {
  const source = `"@_xlfn.SINGLE(A1)"&'At@Sheet'!A1&Sales[@Amount]&[@Amount]&SINGLE(2)&IFERROR(@A1:A3,#N/A)`;
  expect(serializeSpreadsheetFormula(source)).toBe(`"@_xlfn.SINGLE(A1)"&'At@Sheet'!A1&Sales[@Amount]&[@Amount]&SINGLE(2)&IFERROR(_xlfn.SINGLE(A1:A3),#N/A)`);
  expect(normalizeSpreadsheetFormula('SINGLE(2)+SINGLE!A1')).toBe('SINGLE(2)+SINGLE!A1');
});

it('keeps imported SINGLE calls atomic as colon endpoints', () => {
  expect(normalizeSpreadsheetFormula('SUM(_xlfn.SINGLE(A1:A3):B3)')).toBe('SUM((@(A1:A3)):B3)');
  expect(normalizeSpreadsheetFormula('_xlfn.SINGLE(A1:A3)#')).toBe('(@(A1:A3))#');
});
