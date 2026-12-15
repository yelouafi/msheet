import { describe, it } from "vitest";
import { ErrorType, err, matrix, runAuditCase } from "./harness";

describe("ADDRESS sheet_text formula coercion", () => {
  // Excel 16.114.1 loc17 generated probe, 2026-11-04; decimal separator normalized to dot.
  it.each([
    ["1E+20", "'1E+20'!$A$1"],
    ["0.0000001", "'0.0000001'!$A$1"],
    ["2.5", "'2.5'!$A$1"],
    ['"x"', "x!$A$1"],
    ['"a b"', "'a b'!$A$1"],
    ['"Données"', "Données!$A$1"],
    ['"a.b"', "a.b!$A$1"],
    ['"_x"', "_x!$A$1"],
    ['"O\'Brien"', "'O''Brien'!$A$1"],
    ['"a-b"', "'a-b'!$A$1"],
    ['"A1"', "'A1'!$A$1"],
    ['"R1C1"', "'R1C1'!$A$1"],
    ["2024", "'2024'!$A$1"],
  ])("converts and quotes sheet_text %s", (sheetText, expected) => {
    runAuditCase({ formula: `ADDRESS(1,1,1,TRUE,${sheetText})`, expected });
  });

  it("lifts numeric sheet_text without losing formula text or quoting", () => {
    runAuditCase({
      formula: "ADDRESS(1,1,1,TRUE,{1E+20;0.0000001;2.5})",
      expected: matrix([["'1E+20'!$A$1"], ["'0.0000001'!$A$1"], ["'2.5'!$A$1"]]),
    });
  });
});

it.each(["1E+20", "0.0000001", "2.5"])(
  "INDIRECT rejects numeric ref_text %s as an invalid reference",
  (refText) => {
    runAuditCase({ formula: `INDIRECT(${refText})`, expected: err(ErrorType.REF) });
  },
);

it('uses workbook decimal separator in ADDRESS sheet text',()=>runAuditCase({formula:'ADDRESS(1,1,1,TRUE,2.5)',
 context:{locale:'fr-FR',decimalSeparator:',',thousandsSeparator:'.'},expected:"'2,5'!$A$1"}));
