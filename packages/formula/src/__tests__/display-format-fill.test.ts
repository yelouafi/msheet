import {expect, it, vi} from "vitest";
import * as parser from "../display-format-parser";
import * as numeric from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import {formatCellDisplay, formatCellScalarValue, getCompiledDisplayFormat, getNumericFillTemplate} from "../display-format";
import {compileDisplayFormat, getDisplayFormatSectionKind} from "../display-format-compiler";
import {parseDisplayFormat, tokenizeDisplayFormat} from "../display-format-parser";

const accounting = String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`;
function display(value: number | string, displayFormat: string) {
  return formatCellDisplay({input: String(value), value: typeof value === "number" ? {kind: "number", value} : value,
    format: {displayFormat}}, "en-US");
}

it.each([
  [1234.5, " 1,234.50   ", {char: " ", index: 1}],
  [-1234.5, "-1,234.50   ", {char: " ", index: 1}],
  [0, " -     ", {char: " ", index: 1}],
  ["abc", " abc ", undefined],
] as const)("keeps accounting text and fill for %s", (value, text, fill) => {
  expect(display(value, accounting)).toEqual(fill ? {text, fill} : {text, valueOffset: 1});
});

it.each([
  ["*-0", 1235, "1235", "-", 0], ["0*-", 1235, "1235", "-", 4],
  ['"x"*.0', 1235, "x1235", ".", 1], ["*.0", -5, "-5", ".", 1],
  ['"x"*.0', -5, "-x5", ".", 2], ["@*.", "abc", "abc", ".", 3],
  ["@*.", "😀\u0000abc", "😀\u0000abc", ".", 6],
  ["*a0*b", 1235, "1235", "b", 4], ["d/m/yyyy*.", 1, "1/1/1900", ".", 8],
  ["[h]:mm*.", -1.5, "-36:00", ".", 6], ["General*-", 5, "5", "-", 1],
  ['"literal"*😀', 5, "literal", "😀", 7], ["h*-mm", 0.5, "1200", "-", 2],
] as const)("lays out %s / %s without changing text", (pattern, value, text, char, index) => {
  expect(display(value, pattern)).toEqual({text, fill: {char, index}});
});

it("keeps only the last fill part, including its full code point", () => {
  const ast = parseDisplayFormat("*a0*😀");
  expect(ast.sections).toHaveLength(1);
  expect(ast.sections[0].parts).toEqual([{kind: "number", raw: "0"}, {kind: "fill", char: "😀"}]);
  expect(compileDisplayFormat("*a0*b").sections[0].parts).toEqual([{kind: "number", raw: "0"}, {kind: "fill", char: "b"}]);
});

it("retains colour and drops a trailing lone star", () => {
  expect(display(-5, "[Red]*.0")).toEqual({text: "-5", color: "#ff0000", fill: {char: ".", index: 1}});
  expect(display(5, "0*")).toEqual({text: "5"});
});

it.each([null, undefined, true, new SpreadsheetError(ErrorType.DIV0)] as CellValue[])("does not fill blank, boolean or error values: %s", value => {
  expect(formatCellDisplay({input: "", value, format: {displayFormat: "*-0"}}, "en-US").fill).toBeUndefined();
});

it.each([
  ["*-0", 5, "5"], ["0*-", 5, "5"], ["0*.0", 0, "00"], ["0.*.00", 1.25, "1.25"],
  ["0.0*.E+00", 1235, "1.2E+03"], ["# *.?/?", 1.5, "1 1/2"], ["*.0%", 0.25, "25%"],
  ["[>10]*.0;0*-", 12, "12"], ['"x"*.0', -5, "-x5"],
  ['"a"*."b"0', 5, "ab5"], [accounting, -1234.5, "-1,234.50   "],
] as const)("preserves the stripped numeric pattern and text: %s", (pattern, value, text) => {
  const stripped = tokenizeDisplayFormat(pattern).filter(token => token.kind !== "fill").map(token => token.raw).join("");
  expect(display(value, pattern).text).toBe(text);
  expect(display(value, pattern).text).toBe(display(value, stripped).text);
  expect(compileDisplayFormat(pattern).sections.map(section => section.numericPattern))
    .toEqual(compileDisplayFormat(stripped).sections.map(section => section.numericPattern));
  expect(formatCellScalarValue({kind: "number", value}, {displayFormat: pattern}, "en-US")).toBe(text);
});

it("rejects a marked numeric result that changes the fill-free output", () => {
  // A numeric grammar may preserve the marker while changing the result. Pin
  // the fallback contract independently of which grammars core accepts today.
  const formatter = vi.spyOn(numeric, "formatNumericForDisplay")
    .mockReturnValueOnce("1235").mockReturnValueOnce("12\u000035.0");
  try {expect(display(1235, "0*.0")).toEqual({text: "1235"});}
  finally {formatter.mockRestore();}
});

it.each(["0", "@", "h:mm", "[h]:mm", '"literal"', "General"])("keeps section kind with fill: %s", pattern => {
  expect(getDisplayFormatSectionKind(parseDisplayFormat(pattern + "*.").sections[0]))
    .toBe(getDisplayFormatSectionKind(parseDisplayFormat(pattern).sections[0]));
});

it("chooses a numeric marker outside both literals and resolved separators", () => {
  expect(formatCellDisplay({input: "1.5", value: {kind: "number", value: 1.5},
    format: {displayFormat: '"\u0000x"*-0.0'}}, "en-US", "mdy", "\u0000", "|"))
    .toEqual({text: "\u0000x1\u00005", fill: {char: "-", index: 2}});
});

it("requires exactly one numeric marker before accepting fill", () => {
  const formatter = vi.spyOn(numeric, "formatNumericForDisplay")
    .mockReturnValueOnce("1235").mockReturnValueOnce("\u00001235\u0000");
  try {expect(display(1235, "*-0")).toEqual({text: "1235"});}
  finally {formatter.mockRestore();}
});

it.each([
  ["ss*-.000", "01.250", 2], ["ss.*-000", "01.250", 3],
  ["ss.0*-00", "01.250", 4], ["ss.00*-0", "01.250", 5], ["ss.000*-", "01.250", 6],
  ["[s].0*-00", "1.250", 3],
] as const)("keeps fractional-second digits across fill in %s", (pattern, text, index) => {
  expect(display(1.25 / 86400, pattern)).toEqual({text, fill: {char: "-", index}});
});

it("counts the duration sign before a fill inside fractional seconds", () => {
  expect(display(-1.25 / 86400, "[s].0*-00")).toEqual({text: "-1.250", fill: {char: "-", index: 4}});
});

it.each([
  ["*-0", "0"], ["0*-", "0"], ["0*.0", "00"], ["0.*.00", "0.00"],
  ["0.0*.E+00", "0.0E+00"], ["# *.?/?", "# ?/?"], ['"a"*."b"0', '"ab"0'],
] as const)("keeps the literal compiled numeric pattern for %s", (pattern, numericPattern) => {
  const compiled = compileDisplayFormat(pattern);
  expect(compiled.sections).toHaveLength(1); expect(compiled.sections[0].numericPattern).toBe(numericPattern);
});

it("keeps all four accounting numeric patterns byte-identical", () => {
  expect(compileDisplayFormat(accounting).sections.map(section => section.numericPattern))
    .toEqual([' #,##0.00" "  ', '"-"#,##0.00" "  ', ' "-"??" "  ', undefined]);
});


it("uses the compiled directive interpretation for numeric fill", () => {
  expect(display(5, "[Red] [Blue]*-0")).toEqual({text: " [Blue]5", color: "#ff0000", fill: {char: "-", index: 7}});
});

it("excludes coalesced adjacent quoted literals from the marker", () => {
  expect(display(5, '\"\u0000\"\"\u0000\"*-0')).toEqual({text: "\u0000\u00005", fill: {char: "-", index: 2}});
});

it.each([
  ['"\u0000"*-0.0', ".", ",", "\u00001.5", 1],
  ["*-0.0", "\u0000", ",", "1\u00005", 0],
  ["*-#,##0.0", ".", "\u0000", "1\u0000234.5", 0],
] as const)("excludes independent marker collision in %s / %s / %s", (pattern, decimal, grouping, text, index) => {
  const value = pattern.includes("#") ? 1234.5 : 1.5;
  expect(formatCellDisplay({input: String(value), value: {kind: "number", value}, format: {displayFormat: pattern}},
    "en-US", "mdy", decimal, grouping)).toEqual({text, fill: {char: "-", index}});
});

it("rejects duplicate markers even when removing one reproduces text", () => {
  const formatter = vi.spyOn(numeric, "formatNumericForDisplay")
    .mockReturnValueOnce("1235\u0000").mockReturnValueOnce("\u00001235\u0000");
  try {expect(display(1235, "*-0")).toEqual({text: "1235\u0000"});}
  finally {formatter.mockRestore();}
});

it("compiles a shared accounting marker template once for 10000 values", () => {
  // Parsing/compilation frequency is the performance contract for this regression.
  const parse = vi.spyOn(parser, "parseDisplayFormat");
  const protect = vi.spyOn(numeric, "protectNumericFormatLiterals");
  const pattern = accounting + '"cache-probe"';
  try {
    const first = display(1, pattern);
    const section = getCompiledDisplayFormat(pattern)!.sections[0];
    const template = getNumericFillTemplate(section, ".", ",");
    const results = [first, ...Array.from({length: 9999}, (_, value) => display(value + 2, pattern))];
    expect(getNumericFillTemplate(section, ".", ",")).toBe(template);
    expect(protect).toHaveBeenCalledTimes(1);
    const regional = getNumericFillTemplate(section, ",", ".");
    expect(regional).not.toBe(template);
    expect(getNumericFillTemplate(section, ",", ".")).toBe(regional);
    expect(protect).toHaveBeenCalledTimes(2);
    expect(template).toEqual({marker: "\u0000", pattern: ' "\u0000"#,##0.00" "  '});
    expect(results).toHaveLength(10000);
    expect(results[9999]).toEqual({text: " 10,000.00   ", fill: {char: " ", index: 1}});
    expect(parse).toHaveBeenCalledTimes(1);
  } finally {parse.mockRestore(); protect.mockRestore();}
});

it.each([
  ["*.General", -5, "-5", ".", 1],
  ['"x"*.General', -5, "x-5", ".", 1],
  ['*."x"General', -5, "x-5", ".", 0],
  ['"-5"*.General', -5, "-5-5", ".", 2],
  ["[<0]*.0;0*-", -5, "-5", ".", 1],
  ["[<0]*.0;0*-", 5, "5", "-", 1],
  ["[<0]*.0;0*-", 0, "0", "-", 1],
  ["mm*-ss", 125 / 86400, "0205", "-", 2],
  ["0*😀", 5, "5", "😀", 1],
] as const)("keeps sign, conditional and forward time metadata for %s / %s", (pattern, value, text, char, index) => {
  expect(display(value, pattern)).toEqual({text, fill: {char, index}});
});
