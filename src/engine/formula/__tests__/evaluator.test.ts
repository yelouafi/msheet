import { describe, it, expect } from "vitest";
import type { FormulaDialectOptions } from "../dialect";
import { tokenize } from "../tokenizer";
import { parse } from "../parser";
import { evaluate, EvalContext } from "../evaluator";
import type { CellValue } from "../../core/types";
import { SpreadsheetError, ErrorType } from "../../core/errors";
import { numberBackend } from "../../numeric";
import { unwrapCellValue } from "../../../test-utils/cell-values";
import { buildDateSerial, buildTimeSerial, type DateOrderPreference } from "../../temporal";

function toCellValue(value: CellValue | number): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

interface ContextOptions {
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
}

function makeContext(
  cells: Record<string, CellValue | number> = {},
  options: ContextOptions = {},
): EvalContext {
  return {
    currentSheet: "Sheet1",
    numeric: numberBackend,
    locale: options.locale,
    dateOrderPreference: options.dateOrderPreference ?? "browser",
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    now: options.now,
    getCellValue(_sheet: string, row: number, col: number): CellValue {
      const key = `${row},${col}`;
      return key in cells ? toCellValue(cells[key]) : null;
    },
    getRangeValues(_sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      const result: CellValue[][] = [];
      for (let r = startRow; r <= endRow; r++) {
        const row: CellValue[] = [];
        for (let c = startCol; c <= endCol; c++) {
          const key = `${r},${c}`;
          row.push(key in cells ? toCellValue(cells[key]) : null);
        }
        result.push(row);
      }
      return result;
    },
  };
}

function evalFormula(
  input: string,
  cells: Record<string, CellValue | number> = {},
  options: FormulaDialectOptions = {},
  contextOptions: ContextOptions = {},
): CellValue {
  const ast = parse(tokenize(input, options));
  return unwrapCellValue(evaluate(ast, makeContext(cells, contextOptions))) as CellValue;
}

describe("evaluator", () => {
  describe("literals", () => {
    it("evaluates numbers", () => {
      expect(evalFormula("42")).toBe(42);
    });

    it("evaluates scientific notation numbers", () => {
      expect(evalFormula("1.2e3")).toBe(1200);
    });

    it("evaluates decimal comma literals when the decimal separator is comma", () => {
      expect(evalFormula("1,5 + 2", {}, { decimalSeparator: "," })).toBe(3.5);
    });

    it("evaluates postfix percent", () => {
      expect(evalFormula("20%")).toBe(0.2);
    });

    it("evaluates strings", () => {
      expect(evalFormula('"hello"')).toBe("hello");
    });

    it("evaluates booleans", () => {
      expect(evalFormula("TRUE")).toBe(true);
      expect(evalFormula("FALSE")).toBe(false);
      expect(evalFormula("VRAI")).toBe(true);
      expect(evalFormula("FAUX")).toBe(false);
    });
  });

  describe("arithmetic", () => {
    it("adds", () => expect(evalFormula("1 + 2")).toBe(3));
    it("subtracts", () => expect(evalFormula("10 - 3")).toBe(7));
    it("multiplies", () => expect(evalFormula("4 * 5")).toBe(20));
    it("multiplies by percent literals", () => expect(evalFormula("200 * 20%")).toBe(40));
    it("applies postfix percent to expressions", () => expect(evalFormula("(10 + 5)%")).toBe(0.15));
    it("evaluates exponentiation", () => expect(evalFormula("2^3")).toBe(8));
    it("gives postfix percent higher precedence than exponentiation", () => expect(evalFormula("20%^2")).toBeCloseTo(0.04));
    it("chains exponentiation left to right", () => expect(evalFormula("2^3^2")).toBe(64));
    it("divides", () => expect(evalFormula("10 / 4")).toBe(2.5));
    it("respects precedence", () => expect(evalFormula("1 + 2 * 3")).toBe(7));
    it("respects parentheses", () => expect(evalFormula("(1 + 2) * 3")).toBe(9));
    it("handles unary minus", () => expect(evalFormula("-5")).toBe(-5));
    it("handles double negation", () => expect(evalFormula("--5")).toBe(5));

    it("returns #DIV/0! on division by zero", () => {
      const result = evalFormula("10 / 0");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);
    });
  });

  describe("string concatenation", () => {
    it("concatenates with &", () => {
      expect(evalFormula('"hello" & " " & "world"')).toBe("hello world");
    });
  });

  describe("comparisons", () => {
    it("greater than", () => expect(evalFormula("5 > 3")).toBe(true));
    it("less than", () => expect(evalFormula("3 < 5")).toBe(true));
    it("equal", () => expect(evalFormula("5 = 5")).toBe(true));
    it("not equal", () => expect(evalFormula("5 <> 3")).toBe(true));
    it("greater or equal", () => expect(evalFormula("5 >= 5")).toBe(true));
    it("less or equal", () => expect(evalFormula("3 <= 5")).toBe(true));
  });

  describe("cell references", () => {
    it("reads cell values", () => {
      expect(evalFormula("A1 + B1", { "0,0": 10, "0,1": 20 })).toBe(30);
    });

    it("treats empty cells as null (0 in arithmetic)", () => {
      expect(evalFormula("A1 + 1")).toBe(1);
    });
  });

  describe("functions", () => {
    it("SUM", () => {
      const cells = { "0,0": 1, "1,0": 2, "2,0": 3 };
      expect(evalFormula("SUM(A1:A3)", cells)).toBe(6);
    });

    it("localized French SUM with semicolon separators", () => {
      const cells = { "0,0": 1, "0,1": 2, "0,2": 3 };
      expect(evalFormula("SOMME(A1;B1;C1)", cells, { decimalSeparator: "," })).toBe(6);
    });

    it("localized French SUM accepts decimal commas in semicolon-separated calls", () => {
      expect(evalFormula("SOMME(1,5;2)", {}, { decimalSeparator: "," })).toBe(3.5);
    });

    it("AVG", () => {
      const cells = { "0,0": 10, "1,0": 20, "2,0": 30 };
      expect(evalFormula("AVG(A1:A3)", cells)).toBe(20);
    });

    it("MIN", () => {
      const cells = { "0,0": 5, "1,0": 2, "2,0": 8 };
      expect(evalFormula("MIN(A1:A3)", cells)).toBe(2);
    });

    it("MAX", () => {
      const cells = { "0,0": 5, "1,0": 2, "2,0": 8 };
      expect(evalFormula("MAX(A1:A3)", cells)).toBe(8);
    });

    it("COUNT", () => {
      const cells = { "0,0": 1, "1,0": "hello", "2,0": 3 };
      expect(evalFormula("COUNT(A1:A3)", cells)).toBe(2);
    });

    it("IF true branch", () => {
      expect(evalFormula("IF(TRUE, 1, 2)")).toBe(1);
    });

    it("IF false branch", () => {
      expect(evalFormula("IF(FALSE, 1, 2)")).toBe(2);
    });

    it("localized French IF", () => {
      expect(evalFormula("SI(VRAI; 1; 2)", {}, { decimalSeparator: "," })).toBe(1);
    });

    it("IF with condition expression", () => {
      const cells = { "0,0": 10 };
      expect(evalFormula("IF(A1 > 5, A1, 0)", cells)).toBe(10);
    });

    it("CONCATENATE", () => {
      expect(evalFormula('CONCATENATE("a", "b", "c")')).toBe("abc");
    });

    it("CONCAT alias", () => {
      expect(evalFormula('CONCAT("a", "b", "c")')).toBe("abc");
    });

    it("keeps commas as argument separators in comma-separated calls", () => {
      expect(evalFormula("SUM(1,2)")).toBe(3);
    });

    it("LEN", () => {
      expect(evalFormula('LEN("hello")')).toBe(5);
    });

    it("UPPER", () => {
      expect(evalFormula('UPPER("hello")')).toBe("HELLO");
    });

    it("LOWER", () => {
      expect(evalFormula('LOWER("HELLO")')).toBe("hello");
    });

    it("TRIM collapses repeated spaces", () => {
      expect(evalFormula('TRIM("  hello   world  ")')).toBe("hello world");
    });

    it("EXACT", () => {
      expect(evalFormula('EXACT("Hello", "Hello")')).toBe(true);
      expect(evalFormula('EXACT("Hello", "hello")')).toBe(false);
    });

    it("SUBSTITUTE replaces all matches by default", () => {
      expect(evalFormula('SUBSTITUTE("banana", "a", "o")')).toBe("bonono");
    });

    it("SUBSTITUTE can replace a specific occurrence", () => {
      expect(evalFormula('SUBSTITUTE("banana", "a", "o", 2)')).toBe("banona");
    });

    it("REPLACE", () => {
      expect(evalFormula('REPLACE("abcdef", 2, 3, "Z")')).toBe("aZef");
    });

    it("FIND is case-sensitive", () => {
      expect(evalFormula('FIND("lo", "Hello")')).toBe(4);
      const result = evalFormula('FIND("LO", "Hello")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("SEARCH is case-insensitive", () => {
      expect(evalFormula('SEARCH("LO", "Hello")')).toBe(4);
    });

    it("ABS", () => {
      expect(evalFormula("ABS(-5)")).toBe(5);
    });

    it("ROUND", () => {
      expect(evalFormula("ROUND(3.14159, 2)")).toBe(3.14);
    });

    it("rounds halves away from zero", () => {
      expect(evalFormula("ROUND(1.005, 2)")).toBe(1.01);
      expect(evalFormula("ROUND(-1.005, 2)")).toBe(-1.01);
    });

    it("MOD", () => {
      expect(evalFormula("MOD(10, 3)")).toBe(1);
    });

    it("POWER", () => {
      expect(evalFormula("POWER(2, 10)")).toBe(1024);
    });

    it("TRUE and FALSE functions", () => {
      expect(evalFormula("TRUE()")).toBe(true);
      expect(evalFormula("FALSE()")).toBe(false);
      expect(evalFormula("VRAI()")).toBe(true);
      expect(evalFormula("FAUX()")).toBe(false);
    });

    it("IFERROR", () => {
      expect(evalFormula('IFERROR(FIND("x", "abc"), 99)')).toBe(99);
      expect(evalFormula('IFERROR(10, 99)')).toBe(10);
    });

    it("NA returns #N/A and IFNA only catches that error type", () => {
      let result = evalFormula("NA()");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);

      expect(evalFormula("IFNA(NA(), 99)")).toBe(99);
      expect(evalFormula("IFNA(10, FIND(\"x\", \"abc\"))")).toBe(10);

      result = evalFormula('IFNA(FIND("x", "abc"), 99)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("XOR returns true when an odd number of arguments are truthy", () => {
      expect(evalFormula("XOR(TRUE, FALSE, TRUE)")).toBe(false);
      expect(evalFormula("XOR(TRUE, 0, 2)")).toBe(false);
      expect(evalFormula("XOR(TRUE, FALSE, 2)")).toBe(false);
      expect(evalFormula("XOR(TRUE, FALSE, FALSE)")).toBe(true);
    });

    it("IFS returns the first matching branch and evaluates lazily", () => {
      expect(evalFormula("IFS(FALSE, 1, 2 < 3, 4, TRUE, 5)")).toBe(4);
      expect(evalFormula('IFS(TRUE, 1, FIND("x", "abc"), 2)')).toBe(1);
    });

    it("IFS returns #N/A when no condition matches", () => {
      const result = evalFormula("IFS(FALSE, 1, 0, 2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("SWITCH matches cases, falls back to defaults, and stays lazy", () => {
      expect(evalFormula('SWITCH(2, 1, "one", 2, "two", "other")')).toBe("two");
      expect(evalFormula('SWITCH("Hi", "hi", 1, 0)')).toBe(1);
      expect(evalFormula('SWITCH("x", "a", 1, "other")')).toBe("other");
      expect(evalFormula('SWITCH(1, 1, 10, FIND("x", "abc"), 20)')).toBe(10);
    });

    it("SWITCH returns #N/A when no case matches and no default is provided", () => {
      const result = evalFormula("SWITCH(3, 1, 10, 2, 20)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("CHAR and CODE convert between text and character codes", () => {
      expect(evalFormula("CHAR(65)")).toBe("A");
      expect(evalFormula('CODE("A")')).toBe(65);
      expect(evalFormula("CHAR(66.9)")).toBe("B");
    });

    it("T and N follow spreadsheet scalar conversion rules", () => {
      expect(evalFormula('T("hello")')).toBe("hello");
      expect(evalFormula("T(42)")).toBe("");
      expect(evalFormula("N(TRUE)")).toBe(1);
      expect(evalFormula("N(FALSE)")).toBe(0);
      expect(evalFormula('N("42")')).toBe(0);
      expect(evalFormula("N(A1)")).toBe(0);
    });

    it("ISNUMBER, ISTEXT, and ISBLANK", () => {
      expect(evalFormula("ISNUMBER(1+2)")).toBe(true);
      expect(evalFormula('ISTEXT("hello")')).toBe(true);
      expect(evalFormula("ISBLANK(A1)")).toBe(true);
      expect(evalFormula('ISNUMBER("hello")')).toBe(false);
    });

    it("DATE, TIME, YEAR, MONTH, and DAY", () => {
      expect(evalFormula("DATE(2024, 1, 2)")).toBe(45293);
      expect(evalFormula("TIME(27, 4, 5)")).toBeCloseTo((3 * 3600 + 4 * 60 + 5) / 86400);
      expect(evalFormula("YEAR(DATE(2024, 1, 2))")).toBe(2024);
      expect(evalFormula("MONTH(DATE(2024, 1, 2))")).toBe(1);
      expect(evalFormula("DAY(DATE(2024, 1, 2))")).toBe(2);
    });

    it("VALUE parses localized numeric and temporal text", () => {
      expect(
        evalFormula(
          'VALUE("1.234,5")',
          {},
          {},
          {
            locale: "fr-FR",
            decimalSeparator: ",",
            thousandsSeparator: ".",
          },
        ),
      ).toBe(1234.5);
      expect(
        evalFormula(
          'VALUE("02/01/2024 15:04:05")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBeCloseTo(
        buildDateSerial(2024, 1, 2) + buildTimeSerial(15, 4, 5),
      );
    });

    it("DATEVALUE and TIMEVALUE split localized date-time text", () => {
      expect(
        evalFormula(
          'DATEVALUE("02/01/2024 15:04:05")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBe(buildDateSerial(2024, 1, 2));
      expect(
        evalFormula(
          'TIMEVALUE("02/01/2024 15:04:05")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBeCloseTo(buildTimeSerial(15, 4, 5));
      expect(
        evalFormula(
          'TIMEVALUE("02/01/2024")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBe(0);
    });

    it("DATEVALUE rejects time-only text", () => {
      const result = evalFormula('DATEVALUE("15:04:05")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("TODAY and NOW use the evaluation clock, including French aliases", () => {
      const now = new Date("2024-01-02T15:04:05Z");
      const expectedToday = buildDateSerial(
        now.getFullYear(),
        now.getMonth() + 1,
        now.getDate(),
      );
      const expectedNow = expectedToday + buildTimeSerial(
        now.getHours(),
        now.getMinutes(),
        now.getSeconds(),
      );

      expect(evalFormula("TODAY()", {}, {}, { now })).toBe(expectedToday);
      expect(evalFormula("NOW()", {}, {}, { now })).toBe(expectedNow);
      expect(
        evalFormula(
          "AUJOURDHUI()",
          {},
          { decimalSeparator: "," },
          { now },
        ),
      ).toBe(expectedToday);
      expect(
        evalFormula(
          "MAINTENANT()",
          {},
          { decimalSeparator: "," },
          { now },
        ),
      ).toBe(expectedNow);
    });

    it("HOUR, MINUTE, SECOND, and WEEKDAY", () => {
      const dateTime = "DATE(2024, 1, 1) + TIME(13, 4, 5)";
      expect(evalFormula(`HOUR(${dateTime})`)).toBe(13);
      expect(evalFormula(`MINUTE(${dateTime})`)).toBe(4);
      expect(evalFormula(`SECOND(${dateTime})`)).toBe(5);
      expect(evalFormula("WEEKDAY(DATE(2024, 1, 1))")).toBe(2);
      expect(evalFormula("WEEKDAY(DATE(2024, 1, 1), 2)")).toBe(1);
      expect(evalFormula("WEEKDAY(DATE(2024, 1, 1), 3)")).toBe(0);
    });

    it("COUNTA counts any non-empty value, including empty text and errors", () => {
      const cells = {
        "0,0": 1,
        "1,0": null,
        "2,0": "",
        "3,0": new SpreadsheetError(ErrorType.REF),
        "4,0": false,
      };
      expect(evalFormula("COUNTA(A1:A5)", cells)).toBe(4);
    });

    it("COUNTBLANK counts empty cells and empty text", () => {
      const cells = {
        "0,0": null,
        "1,0": "",
        "2,0": 0,
        "3,0": false,
      };
      expect(evalFormula("COUNTBLANK(A1:A4)", cells)).toBe(2);
    });

    it("localized French COUNTBLANK resolves dotted names", () => {
      const cells = {
        "1,0": "",
      };
      expect(evalFormula("NB.VIDE(A1:A3)", cells, { decimalSeparator: "," })).toBe(3);
    });

    it("PRODUCT multiplies numeric values and ignores non-numeric references", () => {
      const cells = {
        "0,0": 3,
        "1,0": "hello",
        "2,0": null,
      };
      expect(evalFormula("PRODUCT(A1:A3, 2)", cells)).toBe(6);
    });

    it("SUMIF, COUNTIF, and AVERAGEIF apply single criteria", () => {
      const cells = {
        "0,0": 1,
        "1,0": 3,
        "2,0": 5,
        "3,0": 7,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
        "3,1": 40,
      };
      expect(evalFormula('SUMIF(A1:A4, ">3", B1:B4)', cells)).toBe(70);
      expect(evalFormula('COUNTIF(A1:A4, ">=3")', cells)).toBe(3);
      expect(evalFormula('AVERAGEIF(B1:B4, ">15")', cells)).toBe(30);
    });

    it("criteria functions support wildcards, blanks, and criteria references", () => {
      const cells = {
        "0,0": "apples",
        "1,0": "apricots",
        "2,0": "bananas",
        "3,0": null,
        "0,1": 1,
        "1,1": 2,
        "2,1": 3,
        "3,1": 4,
        "0,2": "ap*",
      };
      expect(evalFormula('COUNTIF(A1:A4, "ap*")', cells)).toBe(2);
      expect(evalFormula('COUNTIF(A1:A4, "")', cells)).toBe(1);
      expect(evalFormula("COUNTIF(A1:A4, C1)", cells)).toBe(2);
      expect(evalFormula('SUMIF(A1:A4, "ap*", B1:B4)', cells)).toBe(3);
    });

    it("SUMIFS, COUNTIFS, and AVERAGEIFS apply multiple criteria", () => {
      const cells = {
        "0,0": "Apples",
        "1,0": "Apples",
        "2,0": "Bananas",
        "3,0": "Carrots",
        "0,1": "Tom",
        "1,1": "Sarah",
        "2,1": "Tom",
        "3,1": "Tom",
        "0,2": 5,
        "1,2": 4,
        "2,2": 22,
        "3,2": 10,
      };
      expect(evalFormula('SUMIFS(C1:C4, A1:A4, "A*", B1:B4, "Tom")', cells)).toBe(5);
      expect(evalFormula('COUNTIFS(A1:A4, "A*", B1:B4, "Tom")', cells)).toBe(1);
      expect(evalFormula('AVERAGEIFS(C1:C4, B1:B4, "Tom", C1:C4, ">6")', cells)).toBe(16);
    });

    it("SUMIF and AVERAGEIF align optional result ranges from their top-left cell", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };
      expect(evalFormula('SUMIF(A1:A3, ">1", B1)', cells)).toBe(50);
      expect(evalFormula('AVERAGEIF(A1:A3, ">1", B1)', cells)).toBe(25);
    });

    it("SUBTOTAL dispatches to supported aggregate functions", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "3,0": null,
        "4,0": "hello",
      };
      expect(evalFormula("SUBTOTAL(9, A1:A5)", cells)).toBe(6);
      expect(evalFormula("SUBTOTAL(1, A1:A3)", cells)).toBe(2);
      expect(evalFormula("SUBTOTAL(2, A1:A5)", cells)).toBe(3);
      expect(evalFormula("SUBTOTAL(3, A1:A5)", cells)).toBe(4);
      expect(evalFormula("SUBTOTAL(109, A1:A5)", cells)).toBe(6);
    });

    it("AGGREGATE can ignore errors for supported functions", () => {
      const cells = {
        "0,0": 1,
        "1,0": new SpreadsheetError(ErrorType.NA),
        "2,0": 3,
      };
      expect(evalFormula("AGGREGATE(9, 6, A1:A3)", cells)).toBe(4);
      const result = evalFormula("AGGREGATE(9, 4, A1:A3)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("localized French criteria and subtotal function names resolve", () => {
      const cells = {
        "0,0": "pommes",
        "1,0": "poires",
        "2,0": "pomelos",
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };
      expect(evalFormula('SOMME.SI(A1:A3;"po*";B1:B3)', cells, { decimalSeparator: "," })).toBe(60);
      expect(evalFormula('NB.SI(A1:A3;"po*")', cells, { decimalSeparator: "," })).toBe(3);
      expect(evalFormula('MOYENNE.SI(B1:B3;">15")', cells, { decimalSeparator: "," })).toBe(25);
      expect(evalFormula('SOUS.TOTAL(9;B1:B3)', cells, { decimalSeparator: "," })).toBe(60);
      expect(evalFormula('AGREGAT(9;6;B1:B3)', cells, { decimalSeparator: "," })).toBe(60);
    });

    it("CLEAN strips ASCII control characters", () => {
      expect(evalFormula('CLEAN("a' + "\u0000" + 'b' + "\u0007" + 'c")')).toBe("abc");
    });

    it("PROPER capitalizes letters after non-letter separators", () => {
      expect(evalFormula('PROPER("2-way STREET")')).toBe("2-Way Street");
    });

    it("REPT repeats text with truncated repeat counts", () => {
      expect(evalFormula('REPT("ab", 3.8)')).toBe("ababab");
      expect(evalFormula('REPT("ab", 0)')).toBe("");
    });

    it("ISERROR, ISERR, ISNA, ISLOGICAL, ISNONTEXT, and TYPE", () => {
      expect(evalFormula('ISERROR(FIND("x", "abc"))')).toBe(true);
      expect(evalFormula('ISERR(FIND("x", "abc"))')).toBe(true);
      expect(evalFormula("ISNA(NA())")).toBe(true);
      expect(evalFormula("ISERR(NA())")).toBe(false);
      expect(evalFormula("ISLOGICAL(TRUE)")).toBe(true);
      expect(evalFormula("ISNONTEXT(A1)")).toBe(true);
      expect(evalFormula('TYPE("hello")')).toBe(2);
      expect(evalFormula("TYPE(TRUE)")).toBe(4);
      expect(evalFormula('TYPE(FIND("x", "abc"))')).toBe(16);
      expect(evalFormula("TYPE(NA())")).toBe(16);
      expect(evalFormula("TYPE(A1:B2)")).toBe(64);
    });

    it("validates text length and start arguments", () => {
      let result = evalFormula('LEFT("abc", -1)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('RIGHT("abc", -1)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('MID("abc", 0, 1)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("COUNT counts direct numeric strings and booleans but ignores text references", () => {
      const cells = { "0,0": "7", "1,0": 4 };
      expect(evalFormula('COUNT("5", TRUE, "hello", A1, A2+1)', cells)).toBe(3);
    });

    it("returns #NAME? for unknown functions", () => {
      const result = evalFormula("UNKNOWN(1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NAME);
    });
  });

  describe("error propagation", () => {
    it("propagates errors through arithmetic", () => {
      const cells = { "0,0": new SpreadsheetError(ErrorType.REF) };
      const result = evalFormula("A1 + 1", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.REF);
    });

    it("returns #VALUE! for range used outside function", () => {
      // This tests a direct range node being evaluated as an expression
      // In practice the parser produces ranges only in valid contexts,
      // but the evaluator handles it defensively
      const ast = parse(tokenize("A1:B2"));
      const result = evaluate(ast, makeContext());
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });
  });

  describe("type coercion", () => {
    it("coerces string to number in arithmetic", () => {
      const cells = { "0,0": "5" };
      expect(evalFormula("A1 + 3", cells)).toBe(8);
    });

    it("returns #VALUE! for non-numeric string in arithmetic", () => {
      const cells = { "0,0": "hello" };
      const result = evalFormula("A1 + 1", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
    });
  });
});
