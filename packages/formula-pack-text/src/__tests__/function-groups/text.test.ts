import { describe, it } from "vitest";
import { SpreadsheetError } from "@msheet/core/errors";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const arabicGrid = [["mcmxii"]];
const concatenateGrid = [[null, null, null], [null, "Andreas", "Hauser"]];
const leftRightGrid = [["Sale Price"]];
const midGrid = [["Fluid Flow"]];
const lenGrid = [[null, "Phoenix, AZ"]];
const exactGrid = [[null, null], [null, null], ["Word", "word"]];
const substituteGrid = [[null], [null], [null], ["Quarter 1, 2011"]];
const replaceGrid = [[null], [null], ["2009"]];
const findGrid = [[null], ["Miriam McGovern"]];
const searchGrid = [[null], [null], ["Profit Margin"], ["margin"]];
const properGrid = [[null], [null], ["2-way street"]];
const upperGrid = [[null], [null], ["Yield"]];
const lowerGrid = [[null], [null], ["Apt. 2B"]];
const tGrid = [[null], ["Rainfall"], [19], [true]];

describe("conformity audit: batch 4 text", () => {
  describe("ARABIC - Microsoft Support", () => {
    runCases([
      ["converts the visible Roman numeral example", { formula: "=ARABIC(A1)", grid: arabicGrid, expected: 1912 }],
      ["accepts simplified ROMAN form output", { formula: '=ARABIC("IM")', expected: 999 }],
    ]);
  });

  describe("CHAR - Microsoft Support", () => {
    runCases([
      ["returns A for character code 65", { formula: "=CHAR(65)", expected: "A" }],
      ["returns #VALUE! for a code outside the documented 1..255 range", { formula: "=CHAR(256)", expected: err(ErrorType.VALUE), conformityTarget: "excluded" }],
    ]);
  });

  describe("CODE - Microsoft Support", () => {
    runCases([
      ['returns 33 for "!"', { formula: '=CODE("!")', expected: 33 }],
    ]);
  });

  describe("CONCATENATE - Microsoft Support", () => {
    runCases([
      [
        "joins first and last name with a space",
        { formula: '=CONCATENATE(B2," ",C2)', grid: concatenateGrid, expected: "Andreas Hauser" },
      ],
      [
        "returns #VALUE! when the concatenated result exceeds the 32,767-character cap",
        {
          formula: '=CONCATENATE(REPT("a",20000),REPT("a",13000))',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "returns #VALUE! when called with zero arguments (MS requires >= 1)",
        { formula: "=CONCATENATE()", expected: err(ErrorType.VALUE) },
      ],
    ]);
  });

  describe("LEFT - Microsoft Support", () => {
    runCases([
      ["returns the first four characters", { formula: "=LEFT(A1,4)", grid: leftRightGrid, expected: "Sale" }],
      [
        "counts a surrogate pair as one character under Excel Unicode semantics",
        { formula: '=LEFT("😀x",1)', expected: "😀" },
      ],
    ]);
  });

  describe("RIGHT - Microsoft Support", () => {
    runCases([
      ["returns the last five characters", { formula: "=RIGHT(A1,5)", grid: leftRightGrid, expected: "Price" }],
      [
        "counts a surrogate pair as one character under Excel Unicode semantics",
        { formula: '=RIGHT("x😀",1)', expected: "😀" },
      ],
    ]);
  });

  describe("MID - Microsoft Support", () => {
    runCases([
      ["returns the substring starting at position seven", { formula: "=MID(A1,7,20)", grid: midGrid, expected: "Flow" }],
      [
        "slices a surrogate pair as one character under Excel Unicode semantics",
        { formula: '=MID("x😀y",2,1)', expected: "😀" },
      ],
    ]);
  });

  describe("LEN - Microsoft Support", () => {
    runCases([
      ["counts all characters in the city/state string", { formula: "=LEN(B1)", grid: lenGrid, expected: 11 }],
      [
        "counts a surrogate pair as one character under Excel Unicode semantics",
        { formula: '=LEN("😀")', expected: 1 },
      ],
    ]);
  });

  describe("CLEAN - Microsoft Support", () => {
    runCases([
      [
        "removes tab and line-feed control characters",
        { formula: '=CLEAN(CHAR(9)&"Monthly report"&CHAR(10))', expected: "Monthly report" },
      ],
    ]);
  });

  describe("TRIM - Microsoft Support", () => {
    runCases([
      [
        "removes leading and trailing spaces",
        { formula: '=TRIM(" First Quarter Earnings ")', expected: "First Quarter Earnings" },
      ],
      [
        "does not remove non-breaking spaces per the Microsoft remarks",
        { formula: '=TRIM(CHAR(160)&"NBSP"&CHAR(160))', expected: "\u00A0NBSP\u00A0" },
      ],
      [
        "does not strip line-feed characters because Excel TRIM only targets ASCII spaces",
        { formula: '=TRIM(CHAR(10)&"Line"&CHAR(10))', expected: "\nLine\n" },
      ],
    ]);
  });

  describe("EXACT - Microsoft Support", () => {
    runCases([
      ["treats differently cased text as non-equal", { formula: "=EXACT(A3,B3)", grid: exactGrid, expected: false }],
      [
        "returns TRUE when comparing a number to its text representation",
        { formula: '=EXACT(1,"1")', expected: true },
      ],
    ]);
  });

  describe("SUBSTITUTE - Microsoft Support", () => {
    runCases([
      [
        "replaces only the third instance of 1",
        { formula: '=SUBSTITUTE(A4,"1","2",3)', grid: substituteGrid, expected: "Quarter 1, 2012" },
      ],
      [
        "returns the original text when instance_num exceeds the occurrence count",
        { formula: '=SUBSTITUTE("a-b-c","-","_",5)', expected: "a-b-c" },
      ],
    ]);
  });

  describe("REPLACE - Microsoft Support", () => {
    runCases([
      ["replaces the last two digits of 2009", { formula: '=REPLACE(A3,3,2,"10")', grid: replaceGrid, expected: "2010" }],
      [
        "counts surrogate pairs as one character under Excel Unicode semantics",
        { formula: '=REPLACE("😀x",1,1,"Z")', expected: "Zx" },
      ],
    ]);
  });

  describe("FIND - Microsoft Support", () => {
    runCases([
      ["finds the next capital M starting at position three", { formula: '=FIND("M",A2,3)', grid: findGrid, expected: 8 }],
      [
        "reports positions using Excel Unicode character counting",
        { formula: '=FIND("y","x😀y")', expected: 3 },
      ],
    ]);
  });

  describe("SEARCH - Microsoft Support", () => {
    runCases([
      ["finds the first e starting from the sixth character", { formula: '=SEARCH("e","Statements",6)', expected: 7 }],
      ["finds a case-insensitive text match", { formula: "=SEARCH(A4,A3)", grid: searchGrid, expected: 8 }],
      [
        "supports question-mark wildcards from the documented remarks",
        { formula: '=SEARCH("m?rgin","Profit Margin")', expected: 8 },
      ],
      [
        "supports asterisk wildcards from the documented remarks",
        { formula: '=SEARCH("Margin*","Profit Margin Report")', expected: 8 },
      ],
      [
        "supports tilde escaping for literal question marks",
        { formula: '=SEARCH("~?","What?")', expected: 5 },
      ],
      [
        "supports tilde escaping for literal asterisks",
        { formula: '=SEARCH("~*","Total*")', expected: 6 },
      ],
      [
        "reports positions using Excel Unicode character counting",
        { formula: '=SEARCH("y","x😀y")', expected: 3 },
      ],
    ]);
  });

  describe("PROPER - Microsoft Support", () => {
    runCases([
      ["capitalizes words around punctuation", { formula: "=PROPER(A3)", grid: properGrid, expected: "2-Way Street" }],
    ]);
  });

  describe("REPT - Microsoft Support", () => {
    runCases([
      ["repeats the pattern three times", { formula: '=REPT("*-",3)', expected: "*-*-*-" }],
      [
        "returns #VALUE! when the repeat count exceeds the documented 32,767-character cap",
        { formula: '=REPT("a",40000)', expected: err(ErrorType.VALUE) },
      ],
    ]);
  });

  describe("UPPER - Microsoft Support", () => {
    runCases([
      ["converts yield to uppercase", { formula: "=UPPER(A3)", grid: upperGrid, expected: "YIELD" }],
    ]);
  });

  describe("LOWER - Microsoft Support", () => {
    runCases([
      ["converts Apt. 2B to lowercase", { formula: "=LOWER(A3)", grid: lowerGrid, expected: "apt. 2b" }],
    ]);
  });

  describe("ROMAN - Microsoft Support", () => {
    runCases([
      ["returns the classic Roman numeral form", { formula: "=ROMAN(499,0)", expected: "CDXCIX" }],
    ]);
  });

  describe("T - Microsoft Support", () => {
    runCases([
      ["returns text unchanged", { formula: "=T(A2)", grid: tGrid, expected: "Rainfall" }],
      ["returns an empty string for numbers", { formula: "=T(A3)", grid: tGrid, expected: "" }],
      ["returns an empty string for logicals", { formula: "=T(A4)", grid: tGrid, expected: "" }],
    ]);
  });

  describe("TEXTJOIN - Microsoft Support", () => {
    runCases([
      [
        "joins values with a delimiter while skipping empty strings",
        { formula: '=TEXTJOIN(",",TRUE,"a","","b")', expected: "a,b" },
      ],
      [
        "keeps empty cells when ignore_empty is FALSE",
        { formula: '=TEXTJOIN(",",FALSE,A1:A3)', cells: { "0,0": "a", "1,0": null, "2,0": "b" }, expected: "a,,b" },
      ],
    ]);
  });

  describe("TEXTBEFORE - Microsoft Support", () => {
    runCases([
      [
        "returns the text before the first space",
        { formula: '=TEXTBEFORE("Jones Smith"," ")', expected: "Jones" },
      ],
      [
        "supports counting delimiters from the end with a negative instance",
        { formula: '=TEXTBEFORE("Little red Riding Hood\'s red hood","red",-2)', expected: "Little " },
      ],
      [
        "falls back to if_not_found when a large instance_num cannot be found",
        { formula: '=TEXTBEFORE("a-b","-",99,0,0,"NF")', expected: "NF" },
      ],
      [
        "uses omitted instance_num before match_mode",
        { formula: '=TEXTBEFORE("AlphaBeta","b",,1)', expected: "Alpha" },
      ],
    ]);
  });

  describe("TEXTAFTER - Microsoft Support", () => {
    runCases([
      [
        "returns the text after the first space",
        { formula: '=TEXTAFTER("Jones Smith"," ")', expected: "Smith" },
      ],
      [
        "can treat the end of the text as a delimiter",
        { formula: '=TEXTAFTER("Socrates"," ",1,0,1)', expected: "" },
      ],
      [
        "falls back to if_not_found when a large instance_num cannot be found",
        { formula: '=TEXTAFTER("a-b","-",99,0,0,"NF")', expected: "NF" },
      ],
      [
        "uses omitted match flags before if_not_found",
        { formula: '=TEXTAFTER("a-b","-",99,,,"NF")', expected: "NF" },
      ],
    ]);
  });

  describe("TEXTSPLIT - Microsoft Support", () => {
    runCases([
      [
        "splits a string by a single column delimiter",
        {
          formula: '=TEXTSPLIT("a,b,c",",")',
          expected: matrix([["a", "b", "c"]]),
        },
      ],
      [
        "supports splitting into multiple rows and columns",
        {
          formula: '=TEXTSPLIT("a,b;c,d",",",";")',
          expected: matrix([["a", "b"], ["c", "d"]]),
        },
      ],
      [
        "honors case-insensitive delimiter matching when match_mode=1",
        {
          formula: '=TEXTSPLIT("A-b","a",,0,1)',
          expected: matrix([["", "-b"]]),
        },
      ],
      [
        "splits on multiple column delimiters from an array constant",
        {
          formula: '=TEXTSPLIT("a,b.c",{",","."})',
          expected: matrix([["a", "b", "c"]]),
        },
      ],
      [
        "splits on multiple row delimiters from an array constant",
        {
          formula: '=TEXTSPLIT("a,b;c,d/e,f",",",{";","/"})',
          expected: matrix([["a", "b"], ["c", "d"], ["e", "f"]]),
        },
      ],
      [
        "pads ragged rows with pad_with",
        {
          formula: '=TEXTSPLIT("a,b;c",",",";",0,0,"pad")',
          expected: matrix([["a", "b"], ["c", "pad"]]),
        },
      ],
      [
        "returns #VALUE! for invalid match_mode",
        {
          formula: '=TEXTSPLIT("a,b",",","|",0,2)',
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });

  describe("UNICHAR - Microsoft Support", () => {
    runCases([
      ["returns A for Unicode code point 65", { formula: "=UNICHAR(65)", expected: "A" }],
      ["returns a supplementary-plane character for code point 128512", { formula: "=UNICHAR(128512)", expected: String.fromCodePoint(128512) }],
    ]);
  });

  describe("UNICODE - Microsoft Support", () => {
    runCases([
      ['returns 65 for "A"', { formula: '=UNICODE("A")', expected: 65 }],
      ["returns the full code point for a supplementary-plane character", { formula: "=UNICODE(UNICHAR(128512))", expected: 128512 }],
    ]);
  });

  describe("VALUETOTEXT - Microsoft Support", () => {
    runCases([
      ["concise mode returns text as-is without quotes", { formula: '=VALUETOTEXT("hello")', expected: "hello" }],
      ['strict mode wraps text in double quotes', { formula: '=VALUETOTEXT("hello",1)', expected: '"hello"' }],
      ["strict differs from concise for text values", { formula: '=VALUETOTEXT("hi",1)', expected: '"hi"' }],
      ["concise mode formats a number as its string value", { formula: "=VALUETOTEXT(123)", expected: "123" }],
      ["concise mode formats TRUE as TRUE", { formula: "=VALUETOTEXT(TRUE)", expected: "TRUE" }],
      ["concise mode formats FALSE as FALSE", { formula: "=VALUETOTEXT(FALSE)", expected: "FALSE" }],
      ["concise mode formats an error as its error text", { formula: '=VALUETOTEXT(1/0)', expected: "#DIV/0!" }],
      ["strict mode preserves an error value instead of stringifying it", { formula: '=VALUETOTEXT(1/0,1)', expected: err(ErrorType.DIV0) }],
      ["concise mode formats a blank cell as empty string", { formula: "=VALUETOTEXT(A1)", grid: [[null]], expected: "" }],
      ["invalid format returns #VALUE!", { formula: '=VALUETOTEXT("x",2)', expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("ARRAYTOTEXT - Microsoft Support", () => {
    runCases([
      [
        "concise mode joins a 2D array with comma-space",
        {
          formula: "=ARRAYTOTEXT(A1:B2)",
          cells: { "0,0": 1, "0,1": 2, "1,0": 3, "1,1": 4 },
          expected: "1, 2, 3, 4",
        },
      ],
      [
        "strict mode wraps output in braces with semicolon row separator",
        {
          formula: "=ARRAYTOTEXT(A1:B2,1)",
          cells: { "0,0": 1, "0,1": "hi", "1,0": true, "1,1": null },
          expected: '{1,"hi";TRUE,}',
        },
      ],
      [
        "strict vs concise differ for text values",
        {
          formula: "=ARRAYTOTEXT(A1:A1,1)",
          cells: { "0,0": "hello" },
          expected: '{"hello"}',
        },
      ],
      [
        "scalar input is treated as a 1x1 array in concise mode",
        { formula: '=ARRAYTOTEXT("scalar")', expected: "scalar" },
      ],
      [
        "invalid format returns #VALUE!",
        {
          formula: "=ARRAYTOTEXT(A1:B1,2)",
          cells: { "0,0": 1, "0,1": 2 },
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });

  describe("runtime regression coverage", () => {
    runCases([
      ["joins text with CONCATENATE", { formula: '=CONCATENATE("a","b","c")', expected: "abc" }],
      ["joins text with the CONCAT alias", { formula: '=CONCAT("a","b","c")', expected: "abc" }],
      ["counts scalar text length", { formula: '=LEN("hello")', expected: 5 }],
      ["uppercases scalar text", { formula: '=UPPER("hello")', expected: "HELLO" }],
      ["lowercases scalar text", { formula: '=LOWER("HELLO")', expected: "hello" }],
      ["collapses repeated ASCII spaces with TRIM", { formula: '=TRIM("  hello   world  ")', expected: "hello world" }],
      ["EXACT returns true for identical text", { formula: '=EXACT("Hello","Hello")', expected: true }],
      ["EXACT returns false for differently cased text", { formula: '=EXACT("Hello","hello")', expected: false }],
      ["SUBSTITUTE replaces all matches by default", { formula: '=SUBSTITUTE("banana","a","o")', expected: "bonono" }],
      ["SUBSTITUTE can replace a specific occurrence", { formula: '=SUBSTITUTE("banana","a","o",2)', expected: "banona" }],
      ["REPLACE swaps a text span", { formula: '=REPLACE("abcdef",2,3,"Z")', expected: "aZef" }],
      ["FIND is case-sensitive when a match exists", { formula: '=FIND("lo","Hello")', expected: 4 }],
      ["FIND returns #VALUE! for case-sensitive misses", { formula: '=FIND("LO","Hello")', expected: err(ErrorType.VALUE) }],
      ["SEARCH is case-insensitive", { formula: '=SEARCH("LO","Hello")', expected: 4 }],
      ["LEFT counts surrogate pairs as one character", { formula: '=LEFT("😀x",1)', expected: "😀" }],
      ["RIGHT counts surrogate pairs as one character", { formula: '=RIGHT("x😀",1)', expected: "😀" }],
      ["MID counts surrogate pairs as one character", { formula: '=MID("x😀y",2,1)', expected: "😀" }],
      ["LEN counts surrogate pairs as one character", { formula: '=LEN("😀")', expected: 1 }],
      ["REPLACE counts surrogate pairs as one character", { formula: '=REPLACE("😀x",1,1,"Z")', expected: "Zx" }],
      ["FIND reports Excel character positions around surrogate pairs", { formula: '=FIND("y","x😀y")', expected: 3 }],
      ["SEARCH reports Excel character positions around surrogate pairs", { formula: '=SEARCH("y","x😀y")', expected: 3 }],
      ["CHAR and CODE convert between text and character codes", { formula: '=CHAR(65)&CODE("A")&CHAR(66.9)', expected: "A65B" }],
      ["TEXTSPLIT respects row delimiters", { formula: '=TEXTSPLIT("a,b;c,d",",",";")', expected: matrix([["a", "b"], ["c", "d"]]) }],
      ["ROWS observes TEXTSPLIT row spills", { formula: '=ROWS(TEXTSPLIT("a,b;c,d",",",";"))', expected: 2 }],
      ["COLUMNS observes TEXTSPLIT column spills", { formula: '=COLUMNS(TEXTSPLIT("a,b;c,d",",",";"))', expected: 2 }],
      ["TEXTSPLIT honors case-insensitive delimiter matching", { formula: '=COLUMNS(TEXTSPLIT("A-b","a","|",0,1))', expected: 2 }],
      ["TEXTBEFORE uses if_not_found for missing large instances", { formula: '=TEXTBEFORE("a-b","-",99,0,0,"NF")', expected: "NF" }],
      ["TEXTAFTER uses if_not_found for missing large instances", { formula: '=TEXTAFTER("a-b","-",99,0,0,"NF")', expected: "NF" }],
      ["CLEAN strips ASCII control characters", { formula: '=CLEAN("a\u0000b\u0007c")', expected: "abc" }],
      ["PROPER capitalizes letters after non-letter separators", { formula: '=PROPER("2-way STREET")', expected: "2-Way Street" }],
      ["REPT truncates repeat counts", { formula: '=REPT("ab",3.8)', expected: "ababab" }],
      ["REPT returns empty text for zero repeats", { formula: '=REPT("ab",0)', expected: "" }],
      ["LEFT rejects negative counts", { formula: '=LEFT("abc",-1)', expected: err(ErrorType.VALUE) }],
      ["RIGHT rejects negative counts", { formula: '=RIGHT("abc",-1)', expected: err(ErrorType.VALUE) }],
      ["MID rejects positions before one", { formula: '=MID("abc",0,1)', expected: err(ErrorType.VALUE) }],
      ["T returns text unchanged", { formula: '=T("hello")', expected: "hello" }],
      ["T returns empty text for non-text values", { formula: "=T(42)", expected: "" }],
      ["ROMAN supports all documented form variants", { formula: '=ROMAN(499,0)&"|"&ROMAN(499,1)&"|"&ROMAN(499,2)&"|"&ROMAN(499,3)&"|"&ROMAN(499,4)', expected: "CDXCIX|LDVLIV|XDIX|VDIV|ID" }],
      ["ROMAN coerces logical forms", { formula: '=ROMAN(499,TRUE)&"|"&ROMAN(499,FALSE)', expected: "CDXCIX|ID" }],
      ["ARABIC decodes standard, simplified, negative, and blank numerals", { formula: '=ARABIC("mxmvii")+ARABIC("ID")+ARABIC("-MMXI")+ARABIC("")', expected: 485 }],
      ["resolves localized French Roman helpers", {
        formula: '=ROMAIN(499;4)&"|"&CHIFFRE.ARABE("ID")',
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: "ID|499",
      }],
      ["ROMAN returns #VALUE! for out-of-range numbers", { formula: "=ROMAN(4000)", expected: err(ErrorType.VALUE) }],
      ["ARABIC returns #VALUE! for non-text input", { formula: "=ARABIC(42)", expected: err(ErrorType.VALUE) }],
      ["ARABIC returns #VALUE! for non-Roman text", { formula: '=ARABIC("ABC")', expected: err(ErrorType.VALUE) }],
    ]);

    runCases([
      ["lifts LEN over arrays", {
        formula: "=LEN(A1:A3)",
        cells: { "0,0": "hello", "1,0": 42, "2,0": null },
        expected: matrix([[5], [2], [0]]),
      }],
      ["lifts UPPER over arrays", {
        formula: "=UPPER(A1:A3)",
        cells: { "0,0": "hello", "1,0": "MiXeD", "2,0": true },
        expected: matrix([["HELLO"], ["MIXED"], ["TRUE"]]),
      }],
      ["lifts LOWER over arrays", {
        formula: "=LOWER(A1:A3)",
        cells: { "0,0": "hello", "1,0": "MiXeD", "2,0": true },
        expected: matrix([["hello"], ["mixed"], ["true"]]),
      }],
      ["lifts TRIM over arrays", {
        formula: "=TRIM(A1:A3)",
        cells: { "0,0": "  hello   world  ", "1,0": "one space", "2,0": null },
        expected: matrix([["hello world"], ["one space"], [""]]),
      }],
      ["lifts CLEAN over arrays", {
        formula: "=CLEAN(A1:A3)",
        cells: { "0,0": "a" + "\u0000" + "b" + "\u0007" + "c", "1,0": "clean", "2,0": null },
        expected: matrix([["abc"], ["clean"], [""]]),
      }],
      ["lifts LEFT over arrays", {
        formula: "=LEFT(A1:A3,B1:B3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,1": 1, "1,1": 2, "2,1": 3 },
        expected: matrix([["a"], ["be"], ["gam"]]),
      }],
      ["lifts RIGHT over arrays", {
        formula: "=RIGHT(A1:A3,B1:B3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,1": 1, "1,1": 2, "2,1": 3 },
        expected: matrix([["a"], ["ta"], ["mma"]]),
      }],
      ["lifts MID over arrays", {
        formula: "=MID(A1:A3,G1:G3,B1:B3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,1": 1, "1,1": 2, "2,1": 3, "0,6": 2, "1,6": 1, "2,6": 3 },
        expected: matrix([["l"], ["be"], ["mma"]]),
      }],
      ["lifts SUBSTITUTE over arrays", {
        formula: "=SUBSTITUTE(A1:A3,D1:D3,E1:E3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,3": "a", "1,3": "t", "2,3": "m", "0,4": "o", "1,4": "z", "2,4": "n" },
        expected: matrix([["olpho"], ["beza"], ["ganna"]]),
      }],
      ["lifts SUBSTITUTE instance numbers over arrays", {
        formula: "=SUBSTITUTE(A1:A3,D1:D3,E1:E3,F1:F3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,3": "a", "1,3": "t", "2,3": "m", "0,4": "o", "1,4": "z", "2,4": "n", "0,5": 2, "1,5": 1, "2,5": 1 },
        expected: matrix([["alpho"], ["beza"], ["ganma"]]),
      }],
      ["lifts REPLACE over arrays", {
        formula: "=REPLACE(A1:A3,B1:B3,1,E1:E3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,1": 1, "1,1": 2, "2,1": 3, "0,4": "o", "1,4": "z", "2,4": "n" },
        expected: matrix([["olpha"], ["bzta"], ["ganma"]]),
      }],
      ["lifts PROPER over arrays", {
        formula: "=PROPER(A1:A3)",
        cells: { "0,0": "two words", "1,0": "MIXED-case", "2,0": "3rd STREET" },
        expected: matrix([["Two Words"], ["Mixed-Case"], ["3Rd Street"]]),
      }],
      ["lifts REPT over arrays", {
        formula: "=REPT(A1:A3,B1:B3)",
        cells: { "0,0": "ha", "1,0": "xo", "2,0": "!", "0,1": 1, "1,1": 2, "2,1": 3 },
        expected: matrix([["ha"], ["xoxo"], ["!!!"]]),
      }],
      ["preserves per-cell validation errors for lifted text helpers", {
        formula: "=LEFT(A1:A3,B1:B3)",
        cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma", "0,1": 1, "1,1": -1, "2,1": 3 },
        expected: matrix([["a"], [err(ErrorType.VALUE)], ["gam"]]),
      }],
      ["applies omitted RIGHT defaults when lifting over arrays", {
        formula: "=RIGHT(A1:A3)",
        cells: { "0,0": "alpha", "1,0": "bet", "2,0": "omic" },
        expected: matrix([["a"], ["t"], ["c"]]),
      }],
      ["lifts CHAR over arrays with per-cell errors", {
        formula: "=CHAR(A1:A4)",
        cells: { "0,0": 65, "1,0": 66, "2,0": 0, "3,0": new SpreadsheetError(ErrorType.NA) },
        expected: matrix([["A"], ["B"], [err(ErrorType.VALUE)], [err(ErrorType.NA)]]),
      }],
      ["lifts CODE over arrays with per-cell errors", {
        formula: "=CODE(A1:A4)",
        cells: { "0,0": "Alpha", "1,0": "", "2,0": new SpreadsheetError(ErrorType.DIV0), "3,0": "beta" },
        expected: matrix([[65], [err(ErrorType.VALUE)], [err(ErrorType.DIV0)], [98]]),
      }],
      ["lifts T over arrays with per-cell errors", {
        formula: "=T(A1:A4)",
        cells: { "0,0": "hello", "1,0": 42, "2,0": true, "3,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([["hello"], [""], [""], [err(ErrorType.VALUE)]]),
      }],
      ["lifts ROMAN over arrays with per-cell validation", {
        formula: "=ROMAN(A1:A4,B1:B4)",
        cells: { "0,0": 499, "1,0": 499, "2,0": 499, "3,0": 9, "0,1": 0, "1,1": 4, "2,1": 5, "3,1": true },
        expected: matrix([["CDXCIX"], ["ID"], [err(ErrorType.VALUE)], ["IX"]]),
      }],
      ["lifts ARABIC over arrays with per-cell validation", {
        formula: "=ARABIC(A1:A4)",
        cells: { "0,0": "mxmvii", "1,0": "ID", "2,0": "oops", "3,0": "-MMXI" },
        expected: matrix([[1997], [499], [err(ErrorType.VALUE)], [-2011]]),
      }],
      ["keeps CONCAT scalar while flattening array inputs in row-major order", {
        formula: '=CONCAT(A1:B2,"!")',
        cells: { "0,0": "a1", "0,1": "b1", "1,0": "a2", "1,1": "b2" },
        expected: "a1b1a2b2!",
      }],
      ["lifts FIND over arrays", {
        formula: "=FIND(E1,A1:A3)",
        cells: { "0,0": "apple", "1,0": "Apple", "2,0": "pear", "0,4": "Ap" },
        expected: matrix([[err(ErrorType.VALUE)], [1], [err(ErrorType.VALUE)]]),
      }],
      ["lifts SEARCH over arrays with array start positions", {
        formula: "=SEARCH(E2,C1:C3,D1:D3)",
        cells: { "0,2": "cocoa", "1,2": "cocoa", "2,2": "cocoa", "0,3": 1, "1,3": 3, "2,3": 5, "1,4": "co" },
        expected: matrix([[1], [3], [err(ErrorType.VALUE)]]),
      }],
      ["lifts EXACT over arrays", {
        formula: "=EXACT(A1:A3,B1:B3)",
        cells: { "0,0": "apple", "1,0": "Apple", "2,0": "pear", "0,1": "apple", "1,1": "APPLE", "2,1": "pear" },
        expected: matrix([[true], [false], [true]]),
      }],
      ["returns #VALUE! for mismatched lifted SEARCH shapes", {
        formula: "=SEARCH(A1:A2,B1:B3)",
        cells: { "0,0": "ap", "1,0": "be", "0,1": "apple", "1,1": "berry", "2,1": "citrus" },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted LEFT shapes", {
        formula: "=LEFT(B1:B3,A1:A2)",
        cells: { "0,0": "ap", "1,0": "be", "0,1": "apple", "1,1": "berry", "2,1": "citrus" },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted ROMAN shapes", {
        formula: "=ROMAN(A1:A2,B1:B3)",
        cells: { "0,0": "ap", "1,0": "be", "0,1": "apple", "1,1": "berry", "2,1": "citrus" },
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });

  describe("REGEXEXTRACT - planned / TDD north star", () => {
    runCases([
      [
        "returns the first regex match as text",
        {
          formula: '=REGEXEXTRACT("order-12345","[0-9]+")',
          expected: "12345",
        },
      ],
      [
        "spills every match as a vertical 1-D array in return_mode 1",
        {
          formula: '=REGEXEXTRACT("a1 b22 c333","[0-9]+",1)',
          expected: matrix([["1"], ["22"], ["333"]]),
        },
      ],
      [
        "returns #N/A when return_mode 1 finds no matches",
        {
          formula: '=REGEXEXTRACT("abc","[0-9]+",1)',
          expected: err(ErrorType.NA),
        },
      ],
      [
        "returns capture groups from the first match as a row array in return_mode 2",
        {
          formula: '=REGEXEXTRACT("2026-04-18","(\\d{4})-(\\d{2})-(\\d{2})",2)',
          expected: matrix([["2026", "04", "18"]]),
        },
      ],
      [
        "returns #N/A in return_mode 2 when the pattern does not match",
        {
          formula: '=REGEXEXTRACT("abc","(\\d+)",2)',
          expected: err(ErrorType.NA),
        },
      ],
      [
        "honors the case_sensitivity flag when 1 is passed",
        {
          formula: '=REGEXEXTRACT("ABC","[a-z]+",0,1)',
          expected: "ABC",
        },
      ],
      [
        "uses omitted return_mode before case_sensitivity",
        {
          formula: '=REGEXEXTRACT("ABC","[a-z]+",,1)',
          expected: "ABC",
        },
      ],
      [
        "is case-sensitive by default so [a-z]+ does not match uppercase text",
        {
          formula: '=REGEXEXTRACT("ABC","[a-z]+")',
          expected: err(ErrorType.NA),
        },
      ],
      [
        "extracts non-ASCII text under Unicode regex semantics",
        {
          formula: '=REGEXEXTRACT("name: élise","\\p{L}+",1)',
          expected: matrix([["name"], ["élise"]]),
        },
      ],
      [
        "returns #VALUE! for an invalid regex pattern",
        {
          formula: '=REGEXEXTRACT("foo","[")',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "returns #N/A when no text matches the pattern",
        {
          formula: '=REGEXEXTRACT("foo","z")',
          expected: err(ErrorType.NA),
        },
      ],
      [
        "array-lifts over a text range in return_mode 0",
        {
          formula: '=REGEXEXTRACT(A1:A2,"[0-9]+")',
          cells: { "0,0": "order-12345", "1,0": "invoice-42" },
          expected: matrix([["12345"], ["42"]]),
        },
      ],
    ]);
  });

  describe("REGEXREPLACE - planned / TDD north star", () => {
    runCases([
      [
        "replaces a matched pattern using capture-group backreferences",
        {
          formula: '=REGEXREPLACE("2026-04-18","(\\d{4})-(\\d{2})-(\\d{2})","$3/$2/$1")',
          expected: "18/04/2026",
        },
      ],
      [
        "replaces only the requested occurrence when occurrence is supplied",
        {
          formula: '=REGEXREPLACE("a b a b a","a","X",2)',
          expected: "a b X b a",
        },
      ],
      [
        "supports negative occurrence values to replace matches counted from the end",
        {
          formula: '=REGEXREPLACE("a b a b a","a","X",-1)',
          expected: "a b a b X",
        },
      ],
      [
        "returns the original text when the pattern does not match",
        {
          formula: '=REGEXREPLACE("abc","z","X")',
          expected: "abc",
        },
      ],
      [
        "honors case-insensitive matching when the case_sensitivity flag is 1",
        {
          formula: '=REGEXREPLACE("ABC","[a-z]","X",0,1)',
          expected: "XXX",
        },
      ],
      [
        "uses omitted occurrence before case_sensitivity",
        {
          formula: '=REGEXREPLACE("ABC","[a-z]","X",,1)',
          expected: "XXX",
        },
      ],
      [
        "is case-sensitive by default so lowercase patterns skip uppercase matches",
        {
          formula: '=REGEXREPLACE("ABC","[a-z]","X")',
          expected: "ABC",
        },
      ],
      [
        "replaces non-ASCII text under Unicode regex semantics",
        {
          formula: '=REGEXREPLACE("élise","\\p{L}","_")',
          expected: "_____",
        },
      ],
      [
        "returns #VALUE! for an invalid regex pattern",
        {
          formula: '=REGEXREPLACE("foo","[","x")',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "array-lifts over a text range with per-cell replacement",
        {
          formula: '=REGEXREPLACE(A1:A2,"[0-9]+","#")',
          cells: { "0,0": "item-42", "1,0": "lot-7" },
          expected: matrix([["item-#"], ["lot-#"]]),
        },
      ],
    ]);
  });

  describe("REGEXTEST - planned / TDD north star", () => {
    runCases([
      [
        "returns TRUE when the pattern matches",
        {
          formula: '=REGEXTEST("order-12345","\\d+")',
          expected: true,
        },
      ],
      [
        "returns FALSE when the pattern has no match (non-anchored)",
        {
          formula: '=REGEXTEST("abc","\\d+")',
          expected: false,
        },
      ],
      [
        "is case-sensitive by default",
        {
          formula: '=REGEXTEST("ABC","abc")',
          expected: false,
        },
      ],
      [
        "supports case-insensitive matching when the flag is enabled",
        {
          formula: '=REGEXTEST("ABC","abc",1)',
          expected: true,
        },
      ],
      [
        "supports PCRE2 inline modifiers used by Excel's regex flavor",
        {
          formula: '=REGEXTEST("ABC","(?i)abc")',
          expected: true,
        },
      ],
      [
        "treats case_sensitivity=0 as case-sensitive just like the default",
        {
          formula: '=REGEXTEST("ABC","abc",0)',
          expected: false,
        },
      ],
      [
        "matches non-ASCII text under Unicode regex semantics",
        {
          formula: '=REGEXTEST("élise","^\\p{L}+$")',
          expected: true,
        },
      ],
      [
        "returns #VALUE! for an invalid regex pattern",
        {
          formula: '=REGEXTEST("x","[")',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "array-lifts over a text range and spills per-cell booleans",
        {
          formula: '=REGEXTEST(A1:A2,"\\d+")',
          cells: { "0,0": "abc", "1,0": "abc42" },
          expected: matrix([[false], [true]]),
        },
      ],
    ]);
  });

  describe("REGEXMATCH (alias) - planned / TDD north star", () => {
    runCases([
      [
        "REGEXMATCH returns a logical match result rather than extracted text",
        {
          formula: '=REGEXMATCH("order-12345","\\d+")',
          expected: true,
        },
      ],
    ]);
  });

  describe("BAHTTEXT - planned / TDD north star", () => {
    runCases([
      [
        "formats zero baht as the documented Thai text",
        {
          formula: "=BAHTTEXT(0)",
          expected: "ศูนย์บาทถ้วน",
        },
      ],
      [
        "formats baht and satang together",
        {
          formula: "=BAHTTEXT(1.25)",
          expected: "หนึ่งบาทยี่สิบห้าสตางค์",
        },
      ],
      [
        "reads million-chunked integers with the standard ล้าน join",
        {
          formula: "=BAHTTEXT(1234567)",
          expected: "หนึ่งล้านสองแสนสามหมื่นสี่พันห้าร้อยหกสิบเจ็ดบาทถ้วน",
        },
      ],
      [
        "prefixes negative values with ลบ",
        {
          formula: "=BAHTTEXT(-21)",
          expected: "ลบยี่สิบเอ็ดบาทถ้วน",
        },
      ],
      [
        "rounds the satang portion to two decimals",
        {
          formula: "=BAHTTEXT(0.505)",
          expected: "ศูนย์บาทห้าสิบเอ็ดสตางค์",
        },
      ],
      [
        "array-lifts over a numeric range, producing per-cell Thai text",
        {
          formula: "=BAHTTEXT(A1:A2)",
          cells: { "0,0": 10, "1,0": 21 },
          expected: matrix([["สิบบาทถ้วน"], ["ยี่สิบเอ็ดบาทถ้วน"]]),
        },
      ],
      [
        "returns #VALUE! for nonnumeric input",
        {
          formula: '=BAHTTEXT("abc")',
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });
});

it("REGEXTEST preserves a literal backslash in both text and pattern", () => {
  runAuditCase({formula: '=REGEXTEST("a\\b","\\\\")', expected: true});
});
it("LEN decodes doubled quotes and counts a backslash as one character", () => {
  runAuditCase({formula: '=LEN("a""b")', expected: 3});
  runAuditCase({formula: '=LEN("a\\b")', expected: 3});
});
it("ARRAYTOTEXT strict doubles quotes and preserves backslashes", () => {
  runAuditCase({formula: '=ARRAYTOTEXT(A1,1)', cells: {"0,0": 'a"b\\c'}, expected: '{"a""b\\c"}'});
});
