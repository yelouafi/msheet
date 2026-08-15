import { describe, it } from "vitest";
import { ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 10 engineering base conversion", () => {
  // -------------------------------------------------------------------------
  // NUMBERVALUE
  // -------------------------------------------------------------------------
  describe("NUMBERVALUE", () => {
    runCases([
      // Basic parse with default separators
      ["parses a plain number string", { formula: '=NUMBERVALUE("1234.56")', expected: 1234.56 }],
      ["parses a number with group separator", { formula: '=NUMBERVALUE("1,234.56")', expected: 1234.56 }],
      // Explicit separators
      ["parses with explicit comma decimal and dot group separator", { formula: '=NUMBERVALUE("1.234,56",",",".")', expected: 1234.56 }],
      ["parses with semicolon decimal and space group separator", { formula: '=NUMBERVALUE("1 000;5",";", " ")', expected: 1000.5 }],
      ["allows default decimal separator before a custom group separator", { formula: '=NUMBERVALUE("1 234.56",," ")', expected: 1234.56 }],
      // Trailing percent
      ["applies single trailing percent", { formula: '=NUMBERVALUE("100%")', expected: 1 }],
      ["applies double trailing percent", { formula: '=NUMBERVALUE("100%%")', expected: 0.01 }],
      ["applies percent with explicit separators", { formula: '=NUMBERVALUE("50,5%",",",".")', expected: 0.505 }],
      // Omitted separators default to "." and ","
      ["omitting both separators defaults to . and ,", { formula: '=NUMBERVALUE("3,000.5")', expected: 3000.5 }],
      // Error cases
      ["empty string returns VALUE error", { formula: '=NUMBERVALUE("")', expected: err(ErrorType.VALUE) }],
      ["same decimal and group separator returns VALUE error", { formula: '=NUMBERVALUE("1.000",".",".")', expected: err(ErrorType.VALUE) }],
      ["multi-char decimal separator returns VALUE error", { formula: '=NUMBERVALUE("1.2","..",";")', expected: err(ErrorType.VALUE) }],
      ["non-numeric text returns VALUE error", { formula: '=NUMBERVALUE("abc")', expected: err(ErrorType.VALUE) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // BIN2DEC
  // -------------------------------------------------------------------------
  describe("BIN2DEC", () => {
    runCases([
      ["converts binary 1100100 to decimal 100", { formula: '=BIN2DEC("1100100")', expected: 100 }],
      ["converts binary 1 to decimal 1", { formula: '=BIN2DEC("1")', expected: 1 }],
      ["converts binary 0 to decimal 0", { formula: '=BIN2DEC("0")', expected: 0 }],
      // Negative (two's complement)
      ["converts two's complement 1111111110 to -2", { formula: '=BIN2DEC("1111111110")', expected: -2 }],
      ["converts two's complement 1000000000 to -512", { formula: '=BIN2DEC("1000000000")', expected: -512 }],
      // Invalid input
      ["rejects string with invalid character 2", { formula: '=BIN2DEC("102")', expected: err(ErrorType.NUM) }],
      ["rejects empty string", { formula: '=BIN2DEC("")', expected: err(ErrorType.NUM) }],
      ["rejects string longer than 10 chars", { formula: '=BIN2DEC("11111111110")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // BIN2HEX
  // -------------------------------------------------------------------------
  describe("BIN2HEX", () => {
    runCases([
      ["converts binary 1100100 to hex 64", { formula: '=BIN2HEX("1100100")', expected: "64" }],
      ["pads to 4 places", { formula: '=BIN2HEX("1100100",4)', expected: "0064" }],
      // Negative
      ["converts two's complement 1111111110 to FFFFFFFFFE", { formula: '=BIN2HEX("1111111110")', expected: "FFFFFFFFFE" }],
      // places ignored for negatives
      ["places is ignored for negative results", { formula: '=BIN2HEX("1111111110",8)', expected: "FFFFFFFFFE" }],
      // places too small
      ["places too small returns NUM error", { formula: '=BIN2HEX("1100100",1)', expected: err(ErrorType.NUM) }],
      // Invalid input
      ["rejects invalid binary digit", { formula: '=BIN2HEX("2")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // BIN2OCT
  // -------------------------------------------------------------------------
  describe("BIN2OCT", () => {
    runCases([
      ["converts binary 1001 to octal 11", { formula: '=BIN2OCT("1001")', expected: "11" }],
      ["pads to 4 places", { formula: '=BIN2OCT("1001",4)', expected: "0011" }],
      // Negative
      ["converts two's complement 1111111110 to 7777777776", { formula: '=BIN2OCT("1111111110")', expected: "7777777776" }],
      // Invalid
      ["rejects invalid binary digit 2", { formula: '=BIN2OCT("102")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // DEC2BIN
  // -------------------------------------------------------------------------
  describe("DEC2BIN", () => {
    runCases([
      ["converts 9 to binary 1001", { formula: "=DEC2BIN(9)", expected: "1001" }],
      ["converts 100 to binary 1100100", { formula: "=DEC2BIN(100)", expected: "1100100" }],
      ["pads to 8 places", { formula: "=DEC2BIN(9,8)", expected: "00001001" }],
      // Negative
      ["converts -2 to two's complement binary", { formula: "=DEC2BIN(-2)", expected: "1111111110" }],
      ["converts -512 to two's complement binary", { formula: "=DEC2BIN(-512)", expected: "1000000000" }],
      // places is ignored for negatives (Excel behavior: always 10 digits)
      ["places is ignored for negative results", { formula: "=DEC2BIN(-2,4)", expected: "1111111110" }],
      // Out of range
      ["returns NUM error for 512", { formula: "=DEC2BIN(512)", expected: err(ErrorType.NUM) }],
      ["returns NUM error for -513", { formula: "=DEC2BIN(-513)", expected: err(ErrorType.NUM) }],
      // places too small
      ["places too small returns NUM error", { formula: "=DEC2BIN(9,1)", expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // DEC2HEX
  // -------------------------------------------------------------------------
  describe("DEC2HEX", () => {
    runCases([
      ["converts 255 to FF", { formula: "=DEC2HEX(255)", expected: "FF" }],
      ["converts 0 to 0", { formula: "=DEC2HEX(0)", expected: "0" }],
      ["pads to 4 places", { formula: "=DEC2HEX(255,4)", expected: "00FF" }],
      // Negative
      ["converts -1 to FFFFFFFFFF", { formula: "=DEC2HEX(-1)", expected: "FFFFFFFFFF" }],
      // Out of range
      ["returns NUM error above max", { formula: "=DEC2HEX(549755813888)", expected: err(ErrorType.NUM) }],
      ["returns NUM error below min", { formula: "=DEC2HEX(-549755813889)", expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // DEC2OCT
  // -------------------------------------------------------------------------
  describe("DEC2OCT", () => {
    runCases([
      ["converts 8 to octal 10", { formula: "=DEC2OCT(8)", expected: "10" }],
      ["converts 58 to octal 72", { formula: "=DEC2OCT(58)", expected: "72" }],
      ["pads to 4 places", { formula: "=DEC2OCT(8,4)", expected: "0010" }],
      // Negative
      ["converts -8 to two's complement octal", { formula: "=DEC2OCT(-8)", expected: "7777777770" }],
      // Out of range
      ["returns NUM error above max", { formula: "=DEC2OCT(536870912)", expected: err(ErrorType.NUM) }],
      ["returns NUM error below min", { formula: "=DEC2OCT(-536870913)", expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // HEX2BIN
  // -------------------------------------------------------------------------
  describe("HEX2BIN", () => {
    runCases([
      ["converts F to binary 1111", { formula: '=HEX2BIN("F")', expected: "1111" }],
      ["pads to 8 places", { formula: '=HEX2BIN("F",8)', expected: "00001111" }],
      // Negative (two's complement)
      ["converts FFFFFFFFFE to -2 binary representation", { formula: '=HEX2BIN("FFFFFFFFFE")', expected: "1111111110" }],
      // Out of range (> 511 or < -512)
      ["returns NUM error for out-of-range hex value", { formula: '=HEX2BIN("200")', expected: err(ErrorType.NUM) }],
      // Invalid digit
      ["rejects invalid hex character", { formula: '=HEX2BIN("XYZ")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // HEX2DEC
  // -------------------------------------------------------------------------
  describe("HEX2DEC", () => {
    runCases([
      ["converts FF to 255", { formula: '=HEX2DEC("FF")', expected: 255 }],
      ["converts 0 to 0", { formula: '=HEX2DEC("0")', expected: 0 }],
      // Negative (two's complement)
      ["converts FFFFFFFFFF to -1", { formula: '=HEX2DEC("FFFFFFFFFF")', expected: -1 }],
      ["converts FFFFFFFFFE to -2", { formula: '=HEX2DEC("FFFFFFFFFE")', expected: -2 }],
      // Invalid
      ["rejects invalid hex character", { formula: '=HEX2DEC("GG")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // HEX2OCT
  // -------------------------------------------------------------------------
  describe("HEX2OCT", () => {
    runCases([
      ["converts F to octal 17", { formula: '=HEX2OCT("F")', expected: "17" }],
      ["converts A to octal 12", { formula: '=HEX2OCT("A")', expected: "12" }],
      ["pads to 4 places", { formula: '=HEX2OCT("F",4)', expected: "0017" }],
      // Negative
      ["converts FFFFFFFFFE to octal two's complement", { formula: '=HEX2OCT("FFFFFFFFFE")', expected: "7777777776" }],
      // Out of range (hex is in range for hex, but converted decimal exceeds octal range)
      ["rejects hex that converts to decimal outside octal range", { formula: '=HEX2OCT("8000000000")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // OCT2BIN
  // -------------------------------------------------------------------------
  describe("OCT2BIN", () => {
    runCases([
      ["converts octal 3 to binary 11", { formula: '=OCT2BIN("3")', expected: "11" }],
      ["converts octal 10 to binary 1000", { formula: '=OCT2BIN("10")', expected: "1000" }],
      ["pads to 4 places", { formula: '=OCT2BIN("3",4)', expected: "0011" }],
      // Negative
      ["converts two's complement 7777777776 to -2 binary", { formula: '=OCT2BIN("7777777776")', expected: "1111111110" }],
      // Out of range (> 511 or < -512)
      ["returns NUM error for octal out of bin range", { formula: '=OCT2BIN("1000")', expected: err(ErrorType.NUM) }],
      // Invalid
      ["rejects invalid octal digit 8", { formula: '=OCT2BIN("8")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // OCT2DEC
  // -------------------------------------------------------------------------
  describe("OCT2DEC", () => {
    runCases([
      ["converts octal 54 to decimal 44", { formula: '=OCT2DEC("54")', expected: 44 }],
      ["converts octal 0 to decimal 0", { formula: '=OCT2DEC("0")', expected: 0 }],
      // Negative (two's complement)
      ["converts two's complement 7777777770 to -8", { formula: '=OCT2DEC("7777777770")', expected: -8 }],
      // Invalid
      ["rejects invalid octal digit 9", { formula: '=OCT2DEC("9")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // OCT2HEX
  // -------------------------------------------------------------------------
  describe("OCT2HEX", () => {
    runCases([
      ["converts octal 100 to hex 40", { formula: '=OCT2HEX("100")', expected: "40" }],
      ["converts octal 7 to hex 7", { formula: '=OCT2HEX("7")', expected: "7" }],
      ["pads to 4 places", { formula: '=OCT2HEX("7",4)', expected: "0007" }],
      // Negative
      ["converts two's complement 7777777770 to hex two's complement", { formula: '=OCT2HEX("7777777770")', expected: "FFFFFFFFF8" }],
      // Invalid
      ["rejects invalid octal digit 9", { formula: '=OCT2HEX("9")', expected: err(ErrorType.NUM) }],
    ]);
  });

  // -------------------------------------------------------------------------
  // Round-trip tests
  // -------------------------------------------------------------------------
  describe("round-trips", () => {
    runCases([
      // DEC -> HEX -> DEC
      ["DEC2HEX then HEX2DEC round-trips 255", { formula: "=HEX2DEC(DEC2HEX(255))", expected: 255 }],
      ["DEC2HEX then HEX2DEC round-trips -1", { formula: "=HEX2DEC(DEC2HEX(-1))", expected: -1 }],
      // DEC -> BIN -> DEC
      ["DEC2BIN then BIN2DEC round-trips 100", { formula: "=BIN2DEC(DEC2BIN(100))", expected: 100 }],
      ["DEC2BIN then BIN2DEC round-trips -2", { formula: "=BIN2DEC(DEC2BIN(-2))", expected: -2 }],
      // DEC -> OCT -> DEC
      ["DEC2OCT then OCT2DEC round-trips 58", { formula: "=OCT2DEC(DEC2OCT(58))", expected: 58 }],
      ["DEC2OCT then OCT2DEC round-trips -8", { formula: "=OCT2DEC(DEC2OCT(-8))", expected: -8 }],
      // BIN -> HEX -> BIN
      ["BIN2HEX then HEX2BIN round-trips 1111", { formula: '=HEX2BIN(BIN2HEX("1111"))', expected: "1111" }],
      // HEX -> OCT -> HEX
      ["HEX2OCT then OCT2HEX round-trips A", { formula: '=OCT2HEX(HEX2OCT("A"))', expected: "A" }],
    ]);
  });
});
