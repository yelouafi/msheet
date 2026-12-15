import {execFileSync, spawnSync} from "node:child_process";
import {mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {fileURLToPath} from "node:url";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, type XlsxCoreCellRecord, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {describe, expect, it} from "vitest";
import {compareXlsxCachedResults, isBlankVsZero, isDecimalSeparator, isErrorVsValue, isNumberMismatch,
  isTextMismatch, isTypeMismatch, isValueVsError} from "./xlsx-cached-diff";

const defaultSettings = {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""};
import {formulaCell, formulaResultFixture} from "../src/__tests__/fixtures/formula-result-ooxml";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
function sheet(name: string, cells: readonly XlsxCoreCellRecord[]): XlsxCoreWorksheetRecord {
  return {name, visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
    rows: [], columns: [], merges: [], cells};
}
function bytes(cells: readonly XlsxCoreCellRecord[], others: XlsxCoreWorksheetRecord[] = []) {
  return writeOoxmlArchive(encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic",
    fullCalculationOnLoad: true, styles: [{}], sheets: [sheet("Parity", cells), ...others]}));
}
function formula(row: number, expression: string, value?: XlsxCoreCellRecord["value"]): XlsxCoreCellRecord {
  return {row, col: 0, formula: {kind: "ordinary", expression}, ...(value === undefined ? {} : {value})};
}

describe("cached-value parity", () => {
  it("counts and samples recalculated differences in first-match categories", async () => {
    const report = await compareXlsxCachedResults(await bytes([
      formula(0, "1+1", {kind: "number", value: 2}),
      formula(1, "1+1", {kind: "number", value: 3}),
      formula(2, '"a"&"b"', {kind: "string", value: "ab"}),
      formula(3, '"a"&"b"', {kind: "string", value: "ax"}),
      formula(4, "1/0", {kind: "error", value: "#DIV/0!"}),
      formula(5, "1/0", {kind: "number", value: 5}),
      formula(6, "1+1", {kind: "error", value: "#N/A"}),
      formula(7, "B9", {kind: "number", value: 0}),
      formula(8, 'TEXT(1.5,"0.0")', {kind: "string", value: "1,5"}),
      formula(9, "1+1", {kind: "string", value: "2"}),
    ]), options);
    expect(report).toEqual({importSettings: defaultSettings, totalFormulaCells: 10, compared: 10, skipped: {}, differing: 6, byCategory: {
      "number-mismatch": {count: 1, samples: [{sheet: "Parity", cell: "A2", formula: "=1+1",
        excel: {kind: "number", value: 3}, msheet: {kind: "number", value: 2}}]},
      "text-mismatch": {count: 1, samples: [{sheet: "Parity", cell: "A4", formula: '="a"&"b"',
        excel: {kind: "string", value: "ax"}, msheet: {kind: "string", value: "ab"}}]},
      "error-vs-value:#DIV/0!": {count: 1, samples: [{sheet: "Parity", cell: "A6", formula: "=1/0",
        excel: {kind: "number", value: 5}, msheet: {kind: "error", value: "#DIV/0!"}}]},
      "value-vs-error": {count: 1, samples: [{sheet: "Parity", cell: "A7", formula: "=1+1",
        excel: {kind: "error", value: "#N/A"}, msheet: {kind: "number", value: 2}}]},
      "decimal-separator": {count: 1, samples: [{sheet: "Parity", cell: "A9", formula: '=TEXT(1.5,"0.0")',
        excel: {kind: "string", value: "1,5"}, msheet: {kind: "string", value: "1.5"}}]},
      "type-mismatch": {count: 1, samples: [{sheet: "Parity", cell: "A10", formula: "=1+1",
        excel: {kind: "string", value: "2"}, msheet: {kind: "number", value: 2}}]},
    }});
  });

  it("compares every formula including empty caches and booleans", async () => {
    expect(await compareXlsxCachedResults(await bytes([
      formula(0, "1+1", {kind: "number", value: 2}),
      formula(1, '"a"&"b"', {kind: "string", value: "ab"}),
      formula(2, "1/0", {kind: "error", value: "#DIV/0!"}),
      formula(3, "B9", {kind: "string", value: ""}),
      formula(4, "B9"),
      formula(5, "TRUE()", {kind: "boolean", value: true}),
      {row: 6, col: 0, value: {kind: "number", value: 123}},
    ]), options)).toEqual({importSettings: defaultSettings, totalFormulaCells: 6, compared: 6, skipped: {}, differing: 2, byCategory: {
      "type-mismatch": {count: 2, samples: [
        {sheet: "Parity", cell: "A4", formula: "=B9", excel: {kind: "string", value: ""}, msheet: {kind: "number", value: 0}},
        {sheet: "Parity", cell: "A5", formula: "=B9", excel: {kind: "blank"}, msheet: {kind: "number", value: 0}},
      ]},
    }});
  });

  it("uses relative numeric tolerance but exact integers and no absolute near-zero tolerance", async () => {
    const report = await compareXlsxCachedResults(await bytes([
      formula(0, "1.5", {kind: "number", value: 1.5000000001}),
      formula(1, "1.5", {kind: "number", value: 1.50001}),
      formula(2, "1000000000000", {kind: "number", value: 1000000000001}),
      formula(3, "0", {kind: "number", value: 0.0000000000001}),
    ]), options);
    expect(report).toEqual({importSettings: defaultSettings, totalFormulaCells: 4, compared: 4, skipped: {}, differing: 3, byCategory: {
      "number-mismatch": {count: 3, samples: [
        {sheet: "Parity", cell: "A2", formula: "=1.5", excel: {kind: "number", value: 1.50001}, msheet: {kind: "number", value: 1.5}},
        {sheet: "Parity", cell: "A3", formula: "=1000000000000", excel: {kind: "number", value: 1000000000001}, msheet: {kind: "number", value: 1000000000000}},
        {sheet: "Parity", cell: "A4", formula: "=0", excel: {kind: "number", value: 0.0000000000001}, msheet: {kind: "number", value: 0}},
      ]},
    }});
  });

  it("maps expanded shared and array formulas across sheets and counts unsupported kinds", async () => {
    const report = await compareXlsxCachedResults(await bytes([
      {row: 0, col: 0, formula: {kind: "shared", expression: "B1+1", reference: "A1:A2", sharedIndex: 0}, value: {kind: "number", value: 1}},
      {row: 1, col: 0, formula: {kind: "shared", expression: null, sharedIndex: 0}, value: {kind: "number", value: 1}},
      {row: 2, col: 0, formula: {kind: "array", expression: "1+1", reference: "A3"}, value: {kind: "number", value: 2}},
      {row: 3, col: 0, formula: {kind: "dynamic-array", expression: "1+1", reference: "A4"}, value: {kind: "number", value: 2}},
    ], [sheet("Other name", [{...formula(1, "1+1", {kind: "number", value: 3}), col: 26}])]), options);
    expect(report).toEqual({importSettings: defaultSettings, totalFormulaCells: 5, compared: 4,
      skipped: {"formula-kind:dynamic-array": 1}, differing: 1,
      byCategory: {"number-mismatch": {count: 1, samples: [{sheet: "Other name", cell: "AA2", formula: "=1+1",
        excel: {kind: "number", value: 3}, msheet: {kind: "number", value: 2}}]}}});
  });

  it("retains decoded ISO date caches and classifies unequal booleans and errors", async () => {
    expect(await compareXlsxCachedResults(await bytes([
      formula(0, "1+1", {kind: "date", value: "2026-01-01T00:00:00.000Z"}),
      formula(1, "TRUE()", {kind: "boolean", value: false}),
      formula(2, "1/0", {kind: "error", value: "#N/A"}),
    ]), options)).toEqual({importSettings: defaultSettings, totalFormulaCells: 3, compared: 3, skipped: {}, differing: 3, byCategory: {
      "type-mismatch": {count: 3, samples: [
        {sheet: "Parity", cell: "A1", formula: "=1+1", excel: {kind: "date", value: "2026-01-01T00:00:00.000Z"}, msheet: {kind: "number", value: 2}},
        {sheet: "Parity", cell: "A2", formula: "=TRUE()", excel: {kind: "boolean", value: false}, msheet: {kind: "boolean", value: true}},
        {sheet: "Parity", cell: "A3", formula: "=1/0", excel: {kind: "error", value: "#N/A"}, msheet: {kind: "error", value: "#DIV/0!"}},
      ]},
    }});
  });

  it.each([{limit: undefined, size: 5}, {limit: 2, size: 2}, {limit: 0, size: 0}])(
    "bounds samples per category with limit $limit while retaining full counts", async ({limit, size}) => {
      const input = await bytes(Array.from({length: 7}, (_, row) => formula(row, "1+1", {kind: "number", value: 3})));
      const report = await compareXlsxCachedResults(input, {...options, sampleLimit: limit});
      expect(report.totalFormulaCells).toBe(7);
      expect(report.compared).toBe(7);
      expect(report.skipped).toEqual({});
      expect(report.differing).toBe(7);
      expect(Object.keys(report.byCategory)).toEqual(["number-mismatch"]);
      expect(report.byCategory["number-mismatch"].count).toBe(7);
      expect(report.byCategory["number-mismatch"].samples).toHaveLength(size);
      if (size > 0) expect(report.byCategory["number-mismatch"].samples[0]).toEqual({sheet: "Parity", cell: "A1", formula: "=1+1",
        excel: {kind: "number", value: 3}, msheet: {kind: "number", value: 2}});
    });

  it.each([-1, 1.5, NaN, Infinity])("rejects invalid sample limit %s", async sampleLimit => {
    await expect(compareXlsxCachedResults(new Uint8Array(), {...options, sampleLimit})).rejects.toThrow("sampleLimit must be a non-negative safe integer.");
  });

  it("CLI prints a summary or JSON and leaves the input directory and bytes intact", async () => {
    const dir = mkdtempSync(join(tmpdir(), "msheet-cached-diff-"));
    const input = await bytes([formula(0, "1+1", {kind: "number", value: 3})]);
    const file = join(dir, "small.xlsx");
    const cli = fileURLToPath(new URL("../scripts/xlsx-cached-diff.ts", import.meta.url));
    try {
      writeFileSync(file, input);
      const run = (...args: string[]) => execFileSync("bun", [cli, file, ...args], {encoding: "utf8"});
      expect(run()).toBe(`Regional settings: ${JSON.stringify(defaultSettings)}\n` + 'Formula cells: 1; compared: 1; skipped: 0; differing: 1\nnumber-mismatch: 1\n  "Parity"!A1 "=1+1" Excel={"kind":"number","value":3} msheet={"kind":"number","value":2}\n');
      expect(JSON.parse(run("--json", "--samples", "0"))).toEqual({importSettings: defaultSettings, totalFormulaCells: 1, compared: 1, skipped: {}, differing: 1,
        byCategory: {"number-mismatch": {count: 1, samples: []}}});
      expect(readdirSync(dir)).toEqual(["small.xlsx"]);
      expect(new Uint8Array(readFileSync(file))).toEqual(input);
    } finally {rmSync(dir, {recursive: true, force: true});}
  });
});

describe("category predicates (Excel, msheet)", () => {
  it("error-vs-value distinguishes the error side", () => {
    expect(isErrorVsValue({kind: "number", value: 5}, {kind: "error", value: "#DIV/0!"})).toBe(true);
    expect(isErrorVsValue({kind: "error", value: "#N/A"}, {kind: "error", value: "#DIV/0!"})).toBe(false);
  });
  it("value-vs-error distinguishes the error side", () => {
    expect(isValueVsError({kind: "error", value: "#N/A"}, {kind: "number", value: 2})).toBe(true);
    expect(isValueVsError({kind: "number", value: 5}, {kind: "error", value: "#DIV/0!"})).toBe(false);
  });
  it("blank-vs-zero requires a numeric Excel zero and msheet blank", () => {
    expect(isBlankVsZero({kind: "number", value: 0}, {kind: "blank"})).toBe(true);
    expect(isBlankVsZero({kind: "string", value: "0"}, {kind: "blank"})).toBe(false);
    expect(isBlankVsZero({kind: "number", value: 0}, {kind: "number", value: 0})).toBe(false);
  });
  it("decimal-separator uses the shared regional punctuation predicate", () => {
    expect(isDecimalSeparator({kind: "string", value: "x 1,5 / 2.7"}, {kind: "string", value: "x 1.5 / 2,7"})).toBe(true);
    expect(isDecimalSeparator({kind: "string", value: "a.b"}, {kind: "string", value: "a,b"})).toBe(false);
    expect(isDecimalSeparator({kind: "string", value: "1,5"}, {kind: "string", value: "1,5"})).toBe(false);
    expect(isDecimalSeparator({kind: "number", value: 1.5}, {kind: "string", value: "1,5"})).toBe(false);
  });
  it("number-mismatch observes relative tolerance and exact integers", () => {
    expect(isNumberMismatch({kind: "number", value: 3}, {kind: "number", value: 2})).toBe(true);
    expect(isNumberMismatch({kind: "number", value: 1.5000000001}, {kind: "number", value: 1.5})).toBe(false);
    expect(isNumberMismatch({kind: "number", value: 1000000000001}, {kind: "number", value: 1000000000000})).toBe(true);
    expect(isNumberMismatch({kind: "number", value: 2}, {kind: "string", value: "2"})).toBe(false);
  });
  it("text-mismatch compares strings exactly", () => {
    expect(isTextMismatch({kind: "string", value: "ax"}, {kind: "string", value: "ab"})).toBe(true);
    expect(isTextMismatch({kind: "string", value: "ab"}, {kind: "string", value: "ab"})).toBe(false);
    expect(isTextMismatch({kind: "number", value: 2}, {kind: "string", value: "2"})).toBe(false);
  });
  it("type-mismatch covers remaining differences and treats cached empty string as blank", () => {
    expect(isTypeMismatch({kind: "string", value: "2"}, {kind: "number", value: 2})).toBe(true);
    expect(isTypeMismatch({kind: "boolean", value: false}, {kind: "boolean", value: true})).toBe(true);
    expect(isTypeMismatch({kind: "error", value: "#N/A"}, {kind: "error", value: "#DIV/0!"})).toBe(true);
    expect(isTypeMismatch({kind: "string", value: ""}, {kind: "blank"})).toBe(false);
    expect(isTypeMismatch({kind: "blank"}, {kind: "blank"})).toBe(false);
    expect(isTypeMismatch({kind: "number", value: 3}, {kind: "number", value: 2})).toBe(false);
  });
});

it("cached-diff applies import settings and records the normalized settings used", async () => {
  const input = await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", 'TEXT(1.5,"General")', "1,5", 't="str"', 't="array" ref="A1"')}</row>`}]);
  expect(await compareXlsxCachedResults(input, {...options, importSettings: {locale: "fr-fr", decimalSeparator: ","}})).toEqual({
    importSettings: {locale: "fr-FR", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: ",", thousandsSeparator: "", currencySymbol: ""},
    totalFormulaCells: 1, compared: 1, skipped: {}, differing: 0, byCategory: {},
  });
  const control = await compareXlsxCachedResults(input, options);
  expect(control.differing).toBe(1);
  expect(control.byCategory).toEqual({"decimal-separator": {count: 1, samples: [{sheet: "S", cell: "A1", formula: '=TEXT(1.5,"General")',
    excel: {kind: "string", value: "1,5"}, msheet: {kind: "string", value: "1.5"}}]}});
});
it("CLI accepts every regional flag and prints only usage for invalid flags", async () => {
  const dir = mkdtempSync(join(tmpdir(), "msheet-regional-cli-"));
  const cli = fileURLToPath(new URL("../scripts/xlsx-cached-diff.ts", import.meta.url));
  const usage = "Usage: bun packages/workbook-xlsx/scripts/xlsx-cached-diff.ts <file.xlsx> [--json] [--samples N] [--locale LOCALE] [--decimal SEP] [--thousands SEP] [--date-order browser|mdy|dmy|ymd] [--currency SYMBOL]\n";
  try {
    const file = join(dir, "generated.xlsx");
    writeFileSync(file, await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", 'TEXT(1.5,"General")', "1,5", 't="str"', 't="array" ref="A1"')}</row>`}]));
    const run = (...args: string[]) => spawnSync("bun", [cli, file, ...args], {encoding: "utf8"});
    const valid = run("--json", "--locale", "fr-fr", "--decimal", ",", "--thousands", " ", "--date-order", "dmy", "--currency", "€");
    expect(valid.status).toBe(0);
    expect(valid.stderr).toBe("");
    expect(JSON.parse(valid.stdout)).toEqual({importSettings: {locale: "fr-FR", functionLanguage: "", decimalSeparator: ",", thousandsSeparator: " ", dateOrderPreference: "dmy", currencySymbol: "€"},
      totalFormulaCells: 1, compared: 1, skipped: {}, differing: 0, byCategory: {}});
    for (const args of [["--decimal", "1"], ["--decimal", ",", "--thousands", ","], ["--locale", "private_invalid_locale"],
      ["--date-order", "private-invalid-order"], ["--thousands", "private-invalid-separator"], ["--currency"], ["--unknown", "private-value"]]) {
      const invalid = run(...args);
      expect(invalid.status).toBe(1);
      expect(invalid.stdout).toBe(usage);
      expect(invalid.stderr).toBe("");
    }
  } finally {rmSync(dir, {recursive: true, force: true});}
});
it("CLI masks malformed OOXML errors without leaking workbook contents", async () => {
  const dir = mkdtempSync(join(tmpdir(), "msheet-private-error-cli-"));
  const cli = fileURLToPath(new URL("../scripts/xlsx-cached-diff.ts", import.meta.url));
  const sentinel = "GENERATED_SECRET_SENTINEL";
  try {
    const file = join(dir, "malformed.xlsx");
    writeFileSync(file, await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell(sentinel, "1+1", "2")}</row>`}]));
    const result = spawnSync("bun", [cli, file, "--json", "--locale", "fr-FR", "--decimal", ",",
      "--thousands", " ", "--date-order", "dmy", "--currency", "€"], {encoding: "utf8"});
    expect(result.status).toBe(1);
    expect(result.stderr).toBe("");
    expect(result.stdout + result.stderr).not.toContain(sentinel);
    expect(result.stdout).toBe("Unable to compare workbook. Check the input file and arguments.\nUsage: bun packages/workbook-xlsx/scripts/xlsx-cached-diff.ts <file.xlsx> [--json] [--samples N] [--locale LOCALE] [--decimal SEP] [--thousands SEP] [--date-order browser|mdy|dmy|ymd] [--currency SYMBOL]\n");
  } finally {rmSync(dir, {recursive: true, force: true});}
});
