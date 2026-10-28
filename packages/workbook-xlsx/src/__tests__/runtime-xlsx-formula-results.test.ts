import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadReader, type WorkbookLoadOptions} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {compareFormulaResults} from "../runtime-xlsx-formula-results";
import {WarningBag} from "../xlsx-codec-shared";
import {parseRuntimeXlsxWorkbook} from "../runtime";
import {formulaResultFixture, formulaCell, legacyResultCells} from "./fixtures/formula-result-ooxml";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const evaluation = {time: 1000, randomSeed: 42};
const message = "2 formula(s) compute differently than the results saved in the file (for example C4, C13). msheet shows its own results.";
const comparisonWarnings = (result: Awaited<ReturnType<typeof parseRuntimeXlsxWorkbook>>) => result.warnings.filter(warning => warning.code === "formula-result" && warning.message.includes("compute differently"));
async function parse(cells: string, fixtureOptions: Parameters<typeof formulaResultFixture>[1] = {}, loadOptions: WorkbookLoadOptions = options) {
  return parseRuntimeXlsxWorkbook(await formulaResultFixture([{name: "S", cells}], fixtureOptions), loadOptions, evaluation);
}

it("separates repaired legacy intersection from remaining cached differences and unverified contexts", async () => {
  const imported = await parse(legacyResultCells);
  expect(imported.warnings).toEqual([
    {code: "unsupported-content", sheetName: "S", message: "2 legacy cell formula(s) use unverified implicit-intersection contexts (for example C4, C13); formulas were retained unchanged and may calculate differently."},
    {code: "formula-result", sheetName: "S", message},
  ]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect(snapshot.cell("sheet-1", {row: 3, col: 2})?.value).toEqual({kind: "number", value: 12});
    // C12 lies outside B1:B5: Excel IIE returns VALUE, matching its cache.
    // The old expectation (30) incorrectly blessed array evaluation here.
    expect(snapshot.cell("sheet-1", {row: 11, col: 2})?.input).toBe("=SUM(@(B1:B5)*2)");
    expect(snapshot.cell("sheet-1", {row: 11, col: 2})?.value).toEqual({kind: "error", type: "#VALUE!"});
    expect(snapshot.cell("sheet-1", {row: 12, col: 2})?.value).toEqual({kind: "number", value: 5});
    expect(snapshot.cell("sheet-1", {row: 0, col: 3})?.value).toEqual({kind: "number", value: 15});
  } finally {loaded.runtime.dispose();}
});
it.each(['fullCalcOnLoad="1"', 'calcMode="manual"'])("skips workbook comparisons for %s", async calcPr => {
  expect(comparisonWarnings(await parse(legacyResultCells, {calcPr}))).toEqual([]);
});
it("excludes volatile anchors and their dependents", async () => {
  expect(comparisonWarnings(await parse(`<row r="1">${formulaCell("A1", "NOW()", "1")}${formulaCell("B1", "A1+1", "2")}</row>`))).toEqual([]);
});
it("uses relative 1e-9 tolerance and near-zero snapping, exact kinds, and raw date-formatted caches", async () => {
  const imported = await parse(`<row r="1">${[
    formulaCell("A1", "0.1+0.2", "0.30000000000000004"), formulaCell("B1", "1", "1.0000000001"),
    formulaCell("C1", "1", "1.00001"), formulaCell("D1", "15", "15", 't="str"'),
    formulaCell("E1", "1"), formulaCell("F1", "DATE(2020,1,1)", "43831", 's="1"'),
    formulaCell("G1", "0", "0.0000000000005"), formulaCell("H1", "0", "0.000000000002"),
  ].join("")}</row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "3 formula(s) compute differently than the results saved in the file (for example C1, D1, H1). msheet shows its own results."}]);
});
it("compares 1904 date caches in the normalized epoch while publishing the runtime date", async () => {
  const imported = await parse(`<row r="1">${formulaCell("A1", "DATE(2020,1,1)", "42369", 's="1"')}</row>`, {date1904: true});
  expect(comparisonWarnings(imported)).toEqual([]);
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(1);
  expect(imported.document.results.cells["sheet-1"][0].data.value).toEqual({kind: "number", value: 43831});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 43831});
  } finally {loaded.runtime.dispose();}
});
it("compares spill child caches when the anchor cache is missing", async () => {
  const imported = await parse(`<row r="1">${formulaCell("A1", "SEQUENCE(3)", undefined, "", 't="array" ref="A1:A3"')}</row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "1 formula(s) compute differently than the results saved in the file (for example A1). msheet shows its own results."}]);
  expect(imported.document.results.cells["sheet-1"].map(cell => ({row: cell.row, col: cell.col, value: cell.data.value}))).toEqual([
    {row: 0, col: 0, value: {kind: "number", value: 1}},
    {row: 1, col: 0, value: {kind: "number", value: 2}},
    {row: 2, col: 0, value: {kind: "number", value: 3}},
  ]);
});
it("pins the relative tolerance just inside and outside 1e-9 at unit and large magnitudes", async () => {
  const imported = await parse(`<row r="1">${[
    formulaCell("A1", "1", "1.0000000009"), formulaCell("B1", "1", "1.0000000011"),
    formulaCell("C1", "1000000000", "1000000000.9"), formulaCell("D1", "1000000000", "1000000001.1"),
  ].join("")}</row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "2 formula(s) compute differently than the results saved in the file (for example B1, D1). msheet shows its own results."}]);
  expect(imported.document.results.cells["sheet-1"].map(cell => cell.data.value)).toEqual([
    {kind: "number", value: 1}, {kind: "number", value: 1},
    {kind: "number", value: 1000000000}, {kind: "number", value: 1000000000},
  ]);
});
it("compares runtime-only spill cells across crossing saved and recomputed extents", async () => {
  const imported = await parse(`<row r="1">${formulaCell("B1", "SEQUENCE(3)", "1", "", 't="array" ref="B1:C1"')}</row><row r="2">${formulaCell("A2", '"x"', "x", 't="str"', 't="array" ref="A2:B3"')}<c r="B2"><v>9</v></c></row><row r="3"><c r="B3"><v>9</v></c></row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "2 formula(s) compute differently than the results saved in the file (for example B1, A2). msheet shows its own results."}]);
  expect(imported.document.results.cells["sheet-1"].map(cell => ({row: cell.row, col: cell.col, value: cell.data.value}))).toEqual([
    {row: 0, col: 1, value: {kind: "number", value: 1}},
    {row: 1, col: 0, value: "x"},
    {row: 1, col: 1, value: {kind: "number", value: 2}},
    {row: 2, col: 1, value: {kind: "number", value: 3}},
  ]);
});
it.each(["3", "9"])("compares spill children and counts the anchor once for tail cache %s", async tail => {
  const imported = await parse(`<row r="1">${formulaCell("A1", "SEQUENCE(3)", "1", "", 't="array" ref="A1:A3"')}</row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>${tail}</v></c></row>`);
  expect(comparisonWarnings(imported)).toEqual(tail === "3" ? [] : [{code: "formula-result", sheetName: "S", message: "1 formula(s) compute differently than the results saved in the file (for example A1). msheet shows its own results."}]);
});
it.each([
  {externalLink: true},
  {definedNames: '<definedName name="External">[1]Other!A1</definedName>'},
])("skips external-workbook comparisons and retains their warning: %j", async external => {
  const imported = await parse(legacyResultCells, external);
  expect(comparisonWarnings(imported)).toEqual([]);
  expect(imported.warnings.filter(warning => warning.code === "external-links")).toHaveLength(1);
});
it("skips the workbook for an external cell reference without linked parts", async () => {
  const imported = await parse(`<row r="1">${formulaCell("A1", "[1]Other!A1", "1")}${formulaCell("B1", "1", "9")}</row>`);
  expect(comparisonWarnings(imported)).toEqual([]);
});
it("reports one sheet-qualified warning per sheet", async () => {
  const imported = await parseRuntimeXlsxWorkbook(await formulaResultFixture([
    {name: "First", cells: `<row r="1">${formulaCell("A1", "1", "9")}</row>`},
    {name: "Second", cells: `<row r="2">${formulaCell("C2", "2", "9")}</row>`},
  ]), options, evaluation);
  expect(comparisonWarnings(imported)).toEqual([
    {code: "formula-result", sheetName: "First", message: "1 formula(s) compute differently than the results saved in the file (for example A1). msheet shows its own results."},
    {code: "formula-result", sheetName: "Second", message: "1 formula(s) compute differently than the results saved in the file (for example C2). msheet shows its own results."},
  ]);
});
it("counts a numeric cache differing from a resource-limit CALC result", async () => {
  const imported = await parse(`<row r="1">${formulaCell("A1", "SEQUENCE(3)", "1")}</row>`, {}, {...options, calculationLimits: {maxArrayCells: 2}});
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(1);
  expect(imported.document.results.cells["sheet-1"][0].data.value).toMatchObject({kind: "error", type: "#CALC!"});
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "1 formula(s) compute differently than the results saved in the file (for example A1). msheet shows its own results."}]);
});
it("skips ISO-date and unsupported-error caches while comparing strings, booleans and error codes exactly", async () => {
  const imported = await parse(`<row r="1">${[
    formulaCell("A1", "1", "2020-01-01T00:00:00Z", 't="d"'),
    ...["#BUSY!", "#CONNECT!", "#BLOCKED!", "#FIELD!", "#UNKNOWN!"].map((error, i) => formulaCell(`${String.fromCharCode(66 + i)}1`, "1", error, 't="e"')),
    formulaCell("H1", '"hello"', "hello", 't="str"'), formulaCell("I1", '"hello"', "Hello", 't="str"'),
    formulaCell("J1", "TRUE()", "1", 't="b"'), formulaCell("K1", "TRUE()", "0", 't="b"'),
    formulaCell("L1", "1/0", "#DIV/0!", 't="e"'), formulaCell("M1", "1/0", "#VALUE!", 't="e"'),
    formulaCell("N1", "FILTER({1},FALSE())", "9"),
  ].join("")}</row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "4 formula(s) compute differently than the results saved in the file (for example I1, K1, M1, N1). msheet shows its own results."}]);
  expect(imported.warnings).toHaveLength(3);
  expect(imported.warnings).toContainEqual({code: "unsupported-content", sheetName: "S", message: "3 legacy cell formula(s) use unverified implicit-intersection contexts (for example J1, K1, N1); formulas were retained unchanged and may calculate differently."});
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(13);
  expect(imported.document.results.cells["sheet-1"].find(cell => cell.col === 13)?.data.value).toMatchObject({kind: "error", type: "#CALC!"});
});
it("compares the saved spill tail even when the recomputed spill shrinks", async () => {
  const imported = await parse(`<row r="1">${formulaCell("A1", "SEQUENCE(2)", "1", "", 't="array" ref="A1:A3"')}</row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "1 formula(s) compute differently than the results saved in the file (for example A1). msheet shows its own results."}]);
});
it("caps examples at five in row-major order without capping the formula count", async () => {
  const imported = await parse(`<row r="1">${["A1", "B1", "C1", "D1", "E1", "F1"].map(address => formulaCell(address, "1", "9")).join("")}</row><row r="2">${formulaCell("A2", "1", "9")}</row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "7 formula(s) compute differently than the results saved in the file (for example A1, B1, C1, D1, E1). msheet shows its own results."}]);
});
it("excludes OFFSET and INDIRECT dependents without treating bracketed string literals as external links", async () => {
  const imported = await parse(`<row r="1"><c r="A1"><v>1</v></c>${formulaCell("B1", "OFFSET(A1,0,0)", "9")}${formulaCell("C1", "B1+1", "9")}${formulaCell("D1", 'INDIRECT("A1")', "9")}${formulaCell("E1", "D1+1", "9")}${formulaCell("F1", '"[1]Other!A1"', "different", 't="str"')}</row>`);
  expect(comparisonWarnings(imported)).toEqual([{code: "formula-result", sheetName: "S", message: "1 formula(s) compute differently than the results saved in the file (for example F1). msheet shows its own results."}]);
});
it("excludes GETTING_DATA at the raw-cache comparison boundary", async () => {
  // The existing XLSX reader rejects underscores in error codes. Exercise the
  // adapter policy directly with a format-native record, without changing it.
  const bytes = await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", "1", "9")}</row>`}]);
  const raw = await readXlsx(bytes), imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    const warnings = new WarningBag();
    const prepared = prepareWorkbookLoad(imported.document, options);
    if (prepared.status !== "prepared") throw Error(prepared.message);
    compareFormulaResults({...raw, workbook: {...raw.workbook, sheets: [{...raw.workbook.sheets[0], cells: [
      {row: 0, col: 0, formula: {kind: "ordinary", expression: "1"}, value: {kind: "error", value: "#GETTING_DATA"}},
    ]}]}}, preparedWorkbookLoadReader(prepared.prepared), warnings);
    expect(warnings.values()).toEqual([]);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1});
  } finally {loaded.runtime.dispose();}
});
