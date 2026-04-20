import { describe, it } from "vitest";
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
        "returns FALSE when comparing a number to its text representation",
        { formula: '=EXACT(1,"1")', expected: false },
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
          formula: '=COLUMNS(TEXTSPLIT("A-b","a","|",0,1))',
          expected: 2,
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
});
