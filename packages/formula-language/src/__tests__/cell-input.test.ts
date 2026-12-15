import { describe, expect, it } from "vitest";
import { createCellDataFromInput, parseInput, isTextInputDisplayFormat } from "../cell-input";
import type { CellData } from "@msheet/core/types";
import { SpreadsheetError } from "@msheet/core/errors";
import { formatCellDisplay } from "@msheet/formula/display-format";

describe("shared cell input semantics", () => {
  it('infers two percent decimals while retaining source precision', () => {
    const cell = createCellDataFromInput('20.000%', {locale: 'en-US'});
    expect(cell.value).toEqual({kind: 'number', value: 0.2});
    expect(cell.source).toEqual({kind: 'number', fractionDigits: 3, isPercent: true});
    expect(cell.format).toEqual({displayFormat: '0.00%'});
    expect(formatCellDisplay(cell, 'en-US')).toEqual({text: '20.00%'});
  });

  // Excel 16.113.3, 2026-10-12: only exact classic error names become errors.
  it.each([
    ["#n/a", "#N/A"], ["#div/0!", "#DIV/0!"], ["#value!", "#VALUE!"],
    ["#ref!", "#REF!"], ["#name?", "#NAME?"], ["#num!", "#NUM!"], ["#null!", "#NULL!"],
    ["#VaLuE!", "#VALUE!"], ["#DiV/0!", "#DIV/0!"],
  ])("parses typed %s as a canonical error literal", (input, canonical) => {
    const cell = createCellDataFromInput(input);
    expect(cell.input).toBe(canonical);
    expect(cell.value).toBeInstanceOf(SpreadsheetError);
    expect(cell.value).toEqual({type: canonical});
    expect(cell.source).toBeUndefined();
  });

  it.each([" #N/A", "#N/A ", "#N/A\n", "#N/A\r\n", "'#N/A", "#N/Ax", "#SPILL!", "#CALC!", "#FIELD!", "#CYCLE!", "#GETTING_DATA", "#VALEUR!"])(
    "keeps %s as text rather than an error literal", input => {
      expect(createCellDataFromInput(input)).toEqual({input, value: input, source: {kind: "text"}});
    },
  );

  it("clears stale source and retains the format when reparsing an error literal", () => {
    const cell = createCellDataFromInput("5%");
    cell.input = "#n/a";
    parseInput(cell);
    expect(cell.input).toBe("#N/A");
    expect(cell.value).toEqual({type: "#N/A"});
    expect(cell.source).toBeUndefined();
    expect(cell.format?.displayFormat).toBe("0%");
    expect(createCellDataFromInput("#N/A", {format: {displayFormat: "0.00"}}).format?.displayFormat).toBe("0.00");
  });

  it("normalizes percent literals and owns supplied formats", () => {
    const format = { bold: true };
    const cell = createCellDataFromInput("12.5%", { locale: "en-US", format });
    format.bold = false;
    expect(cell.value).toEqual({ kind: "number", value: 0.125 });
    expect(cell.source).toEqual({ kind: "number", fractionDigits: 1, isPercent: true });
    expect(cell.format).toMatchObject({ bold: true, displayFormat: "0.00%" });
  });

  it("preserves inferred and explicit formats when reparsing", () => {
    const cell = createCellDataFromInput("5%");
    cell.input = "text";
    parseInput(cell);
    expect(cell.format?.displayFormat).toBe("0%");
    const explicit: CellData = { input: "5%", value: null, format: { displayFormat: "0.00" } };
    parseInput(explicit);
    expect(explicit.format?.displayFormat).toBe("0.00");
  });

  it("normalizes localized numeric and boolean input", () => {
    expect(createCellDataFromInput("12,5", { locale: "fr-FR", decimalSeparator: "," }).value).toEqual({ kind: "number", value: 12.5 });
    expect(createCellDataFromInput("VRAI", { locale: "fr-FR" }).value).toBe(true);
  });

  it("canonicalizes formula syntax without evaluating it", () => {
    const cell = createCellDataFromInput("=1,5+2", { locale: "fr-FR", decimalSeparator: "," });
    expect(cell.input).toBe("=1.5+2");
    expect(cell.source).toEqual({ kind: "formula" });
    expect(cell.value).toBeNull();
  });
});

it.each([
 ["1.2345", "1.2345"], ["2,5%", {kind:"number",value:.025}],
 ["(5)", "(5)"], ["€5", "€5"], ["31.12.2022", {kind:"number",value:44926}],
 ["1/2", "1/2"],
] as const)("L2b1 leaves fr-FR cell typing %j unchanged", (input, expected) => {
 expect(createCellDataFromInput(input,{locale:"fr-FR",decimalSeparator:",",thousandsSeparator:".",dateOrderPreference:"dmy"}).value).toEqual(expected);
});

it.each([
  ["31.12.2022", {kind: "number", value: 44926}, {kind: "temporal", temporalKind: "date"}],
  ["1/2", "1/2", {kind: "text"}], ["2/2022", "2/2022", {kind: "text"}],
  ["25:00", {kind: "number", value: 25/24}, {kind: "temporal", temporalKind: "time"}], ["Feb-2", "Feb-2", {kind: "text"}],
] as const)("cell input retains input grammar and source for %s", (input, value, source) => {
  const cell = createCellDataFromInput(input, {locale: "fr-FR", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: "."});
  expect(cell.value).toEqual(value);
  expect(cell.source).toEqual(source);
});

it.each(["7", "", "=1+2", "text"])("preserves an explicit-default format while parsing %s", input => {
  expect(createCellDataFromInput(input, {format: {}}).format).toEqual({});
  expect(createCellDataFromInput(input).format).toBeUndefined();
});


describe("Excel text format input", () => {
  it.each(["@", '"x"@', "General;@"])("stores every nonempty input as text under %s", displayFormat => {
    const inputs = ["=1+1", "TRUE", "1/2", "00123", "'abc", " 00123 ", "#N/A"];
    const cells = inputs.map(input => createCellDataFromInput(input, {format: {displayFormat}}));
    expect(cells.map(cell => [cell.value, cell.source])).toEqual([
      ["=1+1", {kind: "text"}], ["TRUE", {kind: "text"}], ["1/2", {kind: "text"}],
      ["00123", {kind: "text"}], ["abc", {kind: "text"}], [" 00123 ", {kind: "text"}], ["#N/A", {kind: "text"}],
    ]);
    expect(createCellDataFromInput("", {format: {displayFormat}})).toMatchObject({value: null, source: undefined});
  });
  it.each(['"@"', "\\@", "0", "General", "_@0", "*@0"])("does not treat literal or escaped @ as text in %s", displayFormat => {
    expect(createCellDataFromInput("00123", {format: {displayFormat}}).value).toEqual({kind: "number", value: 123});
  });
});

it("recognizes text placeholders without confusing quoted, escaped, spacing or fill literals", () => {
  expect(["@", '\"x\"@', "General;@", '0;0;0;@', '\"@\"', "\\@", "_@0", "*@0", "General", undefined]
    .map(isTextInputDisplayFormat)).toEqual([true, true, true, false, false, false, false, false, false, false]);
});

it.each(["@", '\"x\"@', '\"y\";@', "General;@", "[Red]General;@", "General;General;@", "General;General;General;@"])("fmtprobe TEXT input under %s", displayFormat => {
  expect(isTextInputDisplayFormat(displayFormat)).toBe(true);
  expect(createCellDataFromInput("00123", {format: {displayFormat}})).toMatchObject({value: "00123", source: {kind: "text"}});
});
it.each(["0;@", "0;0;@", "0;0;0;@", '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', "#;@", "?;@", "0.00;@", '\"a\"0;@', "@;0", "yyyy;@", "hh:mm;@", "[h];@"])("fmtprobe numeric or temporal format %s keeps numeric parsing", displayFormat => {
  expect(isTextInputDisplayFormat(displayFormat)).toBe(false);
  expect(createCellDataFromInput("00123", {format: {displayFormat}})).toMatchObject({value: {kind: "number", value: 123}, source: {kind: "number"}});
});
it.each(['"0#?ymdhs";@', "\\0\\#\\?\\y;@", "[Red][>0]General;@"])("ignores quoted, escaped and directive numeric/date characters in %s", displayFormat => {
  expect(createCellDataFromInput("00123", {format: {displayFormat}}).value).toBe("00123");
});

it.each(['en-US', 'fr-FR'])('keeps percent family precision and custom formats in %s', locale => {
  const options = {locale, decimalSeparator: locale === 'fr-FR' ? ',' : '.'};
  const input = locale === 'fr-FR' ? '2,345%' : '2.345%';
  for (const format of [{displayFormat: '0.00%'}, {displayFormat: 'm/d/yyyy'}]) {
    const cell = createCellDataFromInput(input, {...options, format});
    expect(cell.value).toEqual({kind: 'number', value: 0.02345});
    expect(cell.format).toEqual(format);
  }
  for (const format of [undefined, {displayFormat: 'General'}]) {
    const cell = createCellDataFromInput('50%', {...options, format});
    expect(cell.value).toEqual({kind: 'number', value: 0.5});
    expect(cell.format).toEqual({displayFormat: '0%'});
  }
});

it.each(['en-US', 'fr-FR'])('keeps non-finite percent inputs as text and accepts finite extremes in %s', locale => {
  const options = {locale, decimalSeparator: locale === 'fr-FR' ? ',' : '.'};
  for (const input of ['1e309', '-1e309', '1e309%', '-1e309%']) {
    expect(createCellDataFromInput(input, options)).toEqual({input, value: input, source: {kind: 'text'}});
  }
  const cell = createCellDataFromInput(locale === 'fr-FR' ? '1,7e308%' : '1.7e308%', options);
  expect(cell.value).toEqual({kind: 'number', value: 1.7e306});
  expect(cell.input).toBe(locale === 'fr-FR' ? '1,7e308%' : '1.7e308%');
  expect(cell.source).toEqual({kind: 'number', fractionDigits: 1, isPercent: true});
  expect(cell.format).toEqual({displayFormat: '0.00%'});
});

it.each([
  ["@", true], ["General;@", true], ["0;0;0;@", false], ["h:mm;@", false], ["[h]:mm;@", false],
] as const)("fill does not change text input classification for %s", (pattern, expected) => {
  expect(isTextInputDisplayFormat(pattern)).toBe(expected);
  expect(isTextInputDisplayFormat(pattern + "*.")).toBe(expected);
});
