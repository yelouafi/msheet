import {afterEach, expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";
import {quoteExcelSheetName} from "../xlsx-codec-shared";

const id = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, col: number, last = row) => ({start: {row, col}, end: {row: last, col}});
afterEach(() => {for (const rt of runtimes.splice(0)) rt.dispose();});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
}
async function seed() {
  const rt = createWorkbookRuntime({rows: 100, cols: 26}, () => {}); runtimes.push(rt);
  await commit(rt, {kind: "sheet.create", name: "Sheet2"});
  await commit(rt, {kind: "sheet.create", name: "Data"});
  await commit(rt, {kind: "sheet.create", name: "My Data"});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [
    ...["a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o"].map((input, row) => ({row, col: 7, input})),
    ...["J1", "J2", "J3", "J4", "J5", "J6", "J7", "J8", "J9"].map((input, row) => ({row, col: 9, input})),
    ...["L10", "L11", "L12", "L13", "L14"].map((input, offset) => ({row: 9 + offset, col: 11, input})),
    {row: 0, col: 2, input: "C1"}, {row: 1, col: 2, input: "C2"}, {row: 0, col: 3, input: "D1"},
  ]});
  for (const sheetId of ["sheet-2", "sheet-3", "sheet-4"]) await commit(rt, {kind: "cells.write", sheetId,
    writes: ["other a", "other b", "other c", "other d", "other e", "other f"].map((input, row) => ({row, col: 7, input: sheetId === "sheet-3" ? `Data ${input}` : sheetId === "sheet-4" ? `My Data ${input}` : input}))});
  return rt;
}
type Configure = (rt: WorkbookRuntime) => Promise<void>;
async function fixture(formula: string, sqref = "A1:A3", dialect = "standard", configure?: Configure) {
  const rt = await seed();
  await configure?.(rt);
  const archive = await readOoxmlArchive((await serializeRuntimeXlsxWorkbook(rt.snapshot().document())).bytes);
  const parts = new Map(archive.parts), path = "xl/worksheets/sheet1.xml";
  const escaped = formula.replace(/&/g, "&amp;").replace(/</g, "&lt;");
  const validation = dialect === "standard"
    ? `<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" errorStyle="stop" sqref="${sqref}"><formula1>${escaped}</formula1></dataValidation></dataValidations>`
    : `<extLst><ext uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" showErrorMessage="1" errorStyle="stop"><x14:formula1><xm:f>${escaped}</xm:f></x14:formula1><xm:sqref>${sqref}</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)).replace("</worksheet>", `${validation}</worksheet>`)));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}
async function imported(formula: string, sqref = "A1:A3", dialect = "standard", configure?: Configure) {
  const parsed = await parseRuntimeXlsxWorkbook(await fixture(formula, sqref, dialect, configure));
  expect(parsed.warnings).toEqual([]);
  const loaded = loadWorkbookRuntime(parsed.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime);
  expect(loaded.runtime.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  return loaded.runtime;
}
const list = (rt: WorkbookRuntime, row: number, col = 0, sheetId = id) => rt.snapshot().dataValidation(sheetId, {row, col})?.list;
async function exported(rt: WorkbookRuntime) {
  const output = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  const raw = await readXlsx(output.bytes);
  expect(raw.workbook.sheets).toHaveLength(4);
  return {output, rules: raw.workbook.sheets[0].dataValidations ?? []};
}
async function roundTrip(rt: WorkbookRuntime) {
  const {output} = await exported(rt);
  expect(output.warnings).toEqual([]);
  const parsed = await parseRuntimeXlsxWorkbook(output.bytes);
  expect(parsed.warnings).toEqual([]);
  const loaded = loadWorkbookRuntime(parsed.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); return loaded.runtime;
}

it("DVL relative import shares A2 dropdown and write membership and exports unchanged", async () => {
  const rt = await imported("H1:H3");
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}});
  expect(list(rt, 1)).toEqual({values: ["b", "c", "d"]});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "d"}]});
  const before = rt.snapshot();
  expect(await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "a"}]})).toMatchObject({status: "rejected", code: "dataValidation", validation: [{allowedValues: ["b", "c", "d"]}]});
  expect(rt.snapshot()).toBe(before);
  expect(rt.snapshot().cell(id, {row: 1, col: 0})?.value).toBe("d");
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: "H1:H3", ranges: [area(0, 0, 2)], dialect: "standard"});
});
it("DVL mixed flags remain byte-identical and resolve A2 to H2:H3", async () => {
  const rt = await imported("$H1:H$3");
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$H1:H$3"}, formulaAnchor: {row: 0, col: 0}});
  expect(list(rt, 1)).toEqual({values: ["b", "c"]});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe("$H1:H$3");
  expect(list(await roundTrip(rt), 1)).toEqual({values: ["b", "c"]});
});
it.each([
  ["A1:A3 C5:C6", "H1:H3", [area(0, 0, 2), area(4, 2, 5)], {row: 0, col: 0}, 4, 2, ["J5", "J6", "J7"]],
  ["B2:B4", "H2:H4", [area(1, 1, 3)], {row: 1, col: 1}, 3, 1, ["d", "e", "f"]],
  ["A5:A6 C1:C2", "H1:H3", [area(4, 0, 5), area(0, 2, 1)], {row: 0, col: 0}, 4, 0, ["e", "f", "g"]],
] as const)("DVL bounding-box anchor and per-cell lists for %s", async (sqref, formula, ranges, anchor, row, col, values) => {
  const rt = await imported(formula, sqref);
  expect(list(rt, row, col)).toEqual({values});
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: `=${formula}`}, formulaAnchor: anchor});
  if (sqref === "A5:A6 C1:C2") {
    expect(list(rt, 0, 2)).toEqual({values: ["J1", "J2", "J3"]});
    expect(list(rt, 1, 2)).toEqual({values: ["J2", "J3", "J4"]});
  }
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: formula, ranges});
  expect(list(await roundTrip(rt), row, col)).toEqual({values});
});
it.each([
  ["C:C", "=C:C", {values: ["C1", "C2"]}, {values: ["D1"]}],
  ["$C:$C", "=$C:$C", {values: ["C1", "C2"]}, {values: ["C1", "C2"]}],
  ["C1:C1048576", "=C1:C1048576", {values: ["C1", "C2"]}, {values: [], error: "deletedRange"}],
  ["$C$1:$C$1048576", "=$C$1:$C$1048576", {values: ["C1", "C2"]}, {values: ["C1", "C2"]}],
] as const)("DVL preserves whole-axis versus explicit full-height %s", async (formula, stored, first, shifted) => {
  const rt = await imported(formula, "A1:B2");
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: stored}, formulaAnchor: {row: 0, col: 0}});
  expect(list(rt, 0)).toEqual(first);
  expect(list(rt, 1, 1)).toEqual(shifted);
  if (formula === "C1:C1048576") expect(list(rt, 1)).toEqual({values: [], error: "deletedRange"});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe(formula);
  const reopened = await roundTrip(rt);
  expect(list(reopened, 0)).toEqual(first); expect(list(reopened, 1, 1)).toEqual(shifted);
});
it.each([["data!h1:h3", "=Data!H1:H3"], ["'my data'!$h1:h$3", "='My Data'!$H1:H$3"]])("L4 DVL x14 disambiguates sheets and retains qualified relative flags: %s", async (formula, stored) => {
  const rt = await imported(formula, "A1:A3", "x14");
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: stored}, formulaAnchor: {row: 0, col: 0}});
  const expected = formula.startsWith("data") ? ["Data other b", "Data other c", "Data other d"] : ["My Data other b", "My Data other c"];
  expect(list(rt, 1)).toEqual({values: expected});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({dialect: "x14", formula1: stored.slice(1)});
  expect(list(await roundTrip(rt), 1)).toEqual({values: expected});
});
it("DVL d Q2 drops the host qualifier so copying A1 to Sheet2 B2 rebinds the list", async () => {
  const rt = await imported("Sheet1!$H$1:$H$3", "A1", "x14");
  await commit(rt, {kind: "range.copy", sourceSheetId: id, sourceRange: area(0, 0), targetSheetId: "sheet-2", targetStart: {row: 1, col: 1}});
  expect(list(rt, 1, 1, "sheet-2")).toEqual({values: ["other a", "other b", "other c"]});
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: "$H$1:$H$3", dialect: "standard"});
  expect(list(await roundTrip(rt), 1, 1, "sheet-2")).toEqual({values: ["other a", "other b", "other c"]});
});
it.each([["h1:h3", "=H1:H3", ["b", "c", "d"]], ["h1", "=H1", ["b"]], ["H3:H1", "=H3:H1", ["b", "c", "d"]]])("DVL parses references before names and resolves reversed relative %s", async (formula, stored, values) => {
  const rt = await imported(formula);
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: stored}, formulaAnchor: {row: 0, col: 0}});
  expect(list(rt, 1)).toEqual({values});
});
it("DVL leaves a bare valid Items source as a named range", async () => {
  const rt = await imported("Items");
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "namedRange", name: "Items"}});
  expect(list(rt, 1)).toEqual({values: [], error: "missingNamedRange"});
});
it.each(["SUM(H1:H3)", "H1,H3", "Sheet1:Data!H1:H3", "C:C5", "H1048577", "(H1:H3)", "#REF!", "Missing!H1:H3"])("DVL unsupported or broken import %s retains its warning and drops the rule", async formula => {
  const parsed = await parseRuntimeXlsxWorkbook(await fixture(formula));
  expect(parsed.document.sheets[id].dataValidationRules ?? []).toEqual([]);
  expect(parsed.warnings.map(warning => warning.message)).toEqual(["An unsupported formula-based validation list source was not imported."]);
});

async function author(rt: WorkbookRuntime, formula: string, ranges: CellRange[], formulaAnchor = {row: 0, col: 0}) {
  await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {ranges,
    condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor}, allowBlank: true, invalidBehavior: "reject"}});
}
it("DVL authored relative rule copied A1:A3 to E10 retains every list through XLSX", async () => {
  const rt = await seed(); await author(rt, "=H1:H3", [area(0, 0, 2)]);
  await commit(rt, {kind: "range.copy", sourceSheetId: id, sourceRange: area(0, 0, 2), targetSheetId: id, targetStart: {row: 9, col: 4}});
  const lists = (runtime: WorkbookRuntime) => [0, 1, 2].map(offset => list(runtime, 9 + offset, 4));
  const expected = [{values: ["L10", "L11", "L12"]}, {values: ["L11", "L12", "L13"]}, {values: ["L12", "L13", "L14"]}];
  expect(lists(rt)).toEqual(expected);
  const reopened = await roundTrip(rt);
  expect(reopened.snapshot().sheet(id).dataValidationRules).toHaveLength(2);
  expect(lists(reopened)).toEqual(expected);
});
it("DVL A2 unbound export rebases A5 to the sqref bounding-box A1", async () => {
  const rt = await seed(); await author(rt, "=H11:H13", [area(4, 0, 5), area(0, 2, 1)], {row: 4, col: 0});
  expect(rt.snapshot().document().sheets[id].dataValidationRules![0].formulaBindings).toBeUndefined();
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: "H7:H9", ranges: [area(4, 0, 5), area(0, 2, 1)]});
  const reopened = await roundTrip(rt);
  expect(list(reopened, 4)).toEqual({values: ["k", "l", "m"]});
  expect(list(reopened, 0, 2)).toEqual({values: ["J7", "J8", "J9"]});
});
it("DVL bound diverged mixed rules export exact split regions without a warning", async () => {
  const rt = await seed(); await author(rt, "=$H1:H$3", [area(0, 0, 2)]);
  await commit(rt, {kind: "range.shiftCells", sheetId: id, range: area(1, 0), axis: "row", operation: "insert"});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(2);
  expect(rules.map(rule => ({formula: rule.formula1, ranges: rule.ranges}))).toEqual([
    {formula: "$H1:H$3", ranges: [area(0, 0, 1)]}, {formula: "$H2:H$3", ranges: [area(2, 0, 3)]},
  ]);
  const reopened = await roundTrip(rt);
  expect([0, 1, 2, 3].map(row => list(reopened, row))).toEqual([
    {values: ["a", "b", "c"]}, {values: ["b", "c"]}, {values: ["b", "c"]}, {values: ["c"]},
  ]);
});
it.each([["=Data!H1:H3", "x14"], ["=H1:H3", "standard"]] as const)("DVL non-reversible export %s retains the existing formula-loss warning and translated REF", async (formula, dialect) => {
  const rt = await seed(); await author(rt, formula, [area(4, 0, 5), area(0, 2, 1)], {row: 4, col: 0});
  const {output, rules} = await exported(rt);
  expect(output.warnings.map(warning => warning.message)).toEqual(["Data-validation formulas lose references when rebased to the XLSX bounding-box anchor; caller-specific results may change. Save as .msheet to preserve these references."]);
  expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: "#REF!", dialect, ranges: [area(4, 0, 5), area(0, 2, 1)]});
});

it.each([
  ["$H1:$H3", ["b", "c", "d"]], ["H$1:H$3", ["a", "b", "c"]], ["$H$1:$H$3", ["a", "b", "c"]],
] as const)("DVL Excel flag form %s round-trips unchanged", async (formula, values) => {
  const rt = await imported(formula);
  expect(list(rt, 1)).toEqual({values});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe(formula);
  expect(list(await roundTrip(rt), 1)).toEqual({values});
});
it.each([["1:1", ["C2", "b", "J2"]], ["$1:$1", ["C1", "D1", "a", "J1"]]] as const)("DVL whole-row flags %s control each cell's list", async (formula, values) => {
  const rt = await imported(formula);
  expect(list(rt, 0)).toEqual({values: ["C1", "D1", "a", "J1"]});
  expect(list(rt, 1)).toEqual({values});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe(formula);
  expect(list(await roundTrip(rt), 1)).toEqual({values});
});

it.each(["H1.Items", "XFE1", "VRAI"])("F1 defined-name source %s populates dropdowns and round-trips without warnings", async name => {
  const rt = await imported(name, "A1:A3", "standard", async source => {
    await commit(source, {kind: "name.setRange", name, sheetId: id, start: {row: 0, col: 7}, end: {row: 2, col: 7}});
  });
  const condition = {kind: "list", source: {kind: "namedRange", name}};
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual(condition);
  expect(list(rt, 1)).toEqual({values: ["a", "b", "c"]});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe(name);
  const reopened = await roundTrip(rt);
  expect(reopened.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  expect(reopened.snapshot().sheet(id).dataValidationRules![0].condition).toEqual(condition);
  expect(list(reopened, 1)).toEqual({values: ["a", "b", "c"]});
});
it.each(["TRUE", "A1.Data", "R1C1"])("F2 ambiguous sheet %s keeps its quoted relative source through XLSX", async name => {
  const formula = `='${name}'!H1:H3`;
  const rt = await imported(formula, "A1:A3", "x14", async source => {
    await commit(source, {kind: "sheet.rename", sheetId: "sheet-3", name});
  });
  const condition = {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}};
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual(condition);
  expect(list(rt, 1)).toEqual({values: ["Data other b", "Data other c", "Data other d"]});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: formula.slice(1), dialect: "x14"});
  const reopened = await roundTrip(rt);
  expect(reopened.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  expect(reopened.snapshot().sheet(id).dataValidationRules![0].condition).toEqual(condition);
  expect(list(reopened, 1)).toEqual({values: ["Data other b", "Data other c", "Data other d"]});
});
it("L1 reversed mixed whole-axis flags follow their endpoints through normalization", async () => {
  const rt = await imported("$E:C", "A1:B1", "standard", async source => {
    await commit(source, {kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 2, input: "axis C"}, {row: 1, col: 2, input: ""}, {row: 0, col: 3, input: "axis D"},
      {row: 0, col: 4, input: "axis E"}, {row: 0, col: 5, input: "axis F"},
    ]});
  });
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=C:$E"}, formulaAnchor: {row: 0, col: 0}});
  expect(list(rt, 0)).toEqual({values: ["axis C", "axis D", "axis E"]});
  expect(list(rt, 0, 1)).toEqual({values: ["axis D", "axis E"]});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe("C:$E");
  expect(list(await roundTrip(rt), 0, 1)).toEqual({values: ["axis D", "axis E"]});
});
it("L2 nonzero mixed export rebase preserves absolute row and relative row", async () => {
  const rt = await seed(); await author(rt, "=$H1:H$7", [area(4, 0, 5)]);
  expect(rt.snapshot().document().sheets[id].dataValidationRules).toHaveLength(1);
  expect(rt.snapshot().document().sheets[id].dataValidationRules![0].formulaBindings).toBeUndefined();
  expect(list(rt, 4)).toEqual({values: ["e", "f", "g"]});
  expect(list(rt, 5)).toEqual({values: ["f", "g"]});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1); expect(rules[0].formula1).toBe("$H5:H$7");
  const reopened = await roundTrip(rt);
  expect(list(reopened, 4)).toEqual({values: ["e", "f", "g"]});
  expect(list(reopened, 5)).toEqual({values: ["f", "g"]});
});
it("L3 fully relative host qualifier drops before cross-sheet copy and standard export", async () => {
  const rt = await imported("Sheet1!H1:H3", "C1:C3", "x14", async source => {
    await commit(source, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: ""}]});
    await commit(source, {kind: "cells.write", sheetId: "sheet-2", writes: [
      {row: 1, col: 8, input: "I2"}, {row: 2, col: 8, input: "I3"}, {row: 3, col: 8, input: "I4"},
    ]});
  });
  expect(rt.snapshot().sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 2}});
  await commit(rt, {kind: "range.copy", sourceSheetId: id, sourceRange: area(0, 2), targetSheetId: "sheet-2", targetStart: {row: 1, col: 3}});
  expect(rt.snapshot().sheet("sheet-2").dataValidationRules).toHaveLength(1);
  expect(list(rt, 1, 3, "sheet-2")).toEqual({values: ["I2", "I3", "I4"]});
  const {output, rules} = await exported(rt);
  expect(output.warnings).toEqual([]); expect(rules).toHaveLength(1);
  expect(rules[0]).toMatchObject({formula1: "H1:H3", dialect: "standard"});
  expect(list(await roundTrip(rt), 1, 3, "sheet-2")).toEqual({values: ["I2", "I3", "I4"]});
});

it.each([
  ["Sheet1", "Sheet1"], ["Sheet2", "Sheet2"], ["ABCD1", "ABCD1"],
  ["_x", "_x"], ["Données", "Données"],
  ["TRUE", "'TRUE'"], ["FALSE", "'FALSE'"], ["VRAI", "'VRAI'"], ["FAUX", "'FAUX'"],
  ["A1.Data", "'A1.Data'"], ["A1", "'A1'"], ["XFD1", "'XFD1'"], ["XFE1", "XFE1"],
  ["xfd1048576", "'xfd1048576'"], ["H1048577", "H1048577"],
  ["R1C1", "'R1C1'"], ["R", "'R'"], ["C", "'C'"], ["RC", "'RC'"], ["rc", "'rc'"],
  ["R2C", "'R2C'"], ["RC3", "'RC3'"], ["false", "'false'"],
  ["true", "'true'"], ["a1", "'a1'"], ["r1c1", "'r1c1'"], ["r", "'r'"], ["c", "'c'"],
  ["Data", "Data"], ["Data.Items", "'Data.Items'"], ["O'Brien", "'O''Brien'"],
  ["My.Sheet", "'My.Sheet'"], ["My Data", "'My Data'"], ["1Sheet", "'1Sheet'"],
])("F2 qualifier serializer applies sheet-name quoting rules to %s", (name, expected) => {
  expect(quoteExcelSheetName(name)).toBe(expected);
});
it("F2 quoted sheet names also survive defined-name and hyperlink export callers", async () => {
  const rt = await seed();
  await commit(rt, {kind: "sheet.rename", sheetId: "sheet-3", name: "TRUE"});
  await commit(rt, {kind: "name.setRange", sheetId: "sheet-3", name: "Choices", start: {row: 0, col: 7}, end: {row: 2, col: 7}});
  await commit(rt, {kind: "cells.annotate", sheetId: id, writes: [
    {row: 0, col: 0, hyperlink: {kind: "range", sheetId: "sheet-3", range: area(0, 7, 2)}},
    {row: 1, col: 0, hyperlink: {kind: "namedRange", name: "Choices"}},
    {row: 2, col: 0, hyperlink: {kind: "range", sheetId: "sheet-3", areas: [area(0, 7), area(2, 7)]}},
  ]});
  const output = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  expect(output.warnings).toEqual([]);
  const raw = await readXlsx(output.bytes);
  expect(raw.workbook.definedNames).toEqual([
    {name: "_msheet_link_1", expression: "'TRUE'!$H$1,'TRUE'!$H$3"},
    {name: "Choices", expression: "'TRUE'!$H$1:$H$3"},
  ]);
  expect(raw.workbook.sheets[0].hyperlinks).toHaveLength(3);
  expect(raw.workbook.sheets[0].hyperlinks!.map(link => link.location)).toEqual(["'TRUE'!$H$1:$H$3", "Choices", "_msheet_link_1"]);
  const reopened = await roundTrip(rt);
  expect(reopened.snapshot().cell(id, {row: 0, col: 0})?.hyperlink).toEqual({kind: "range", sheetId: "sheet-3", range: area(0, 7, 2)});
  expect(reopened.snapshot().cell(id, {row: 1, col: 0})?.hyperlink).toEqual({kind: "namedRange", name: "Choices"});
  expect(reopened.snapshot().cell(id, {row: 2, col: 0})?.hyperlink).toEqual({kind: "namedRange", name: "_msheet_link_1"});
  expect(reopened.snapshot().staticNamedReference(id, "_msheet_link_1")).toEqual({status: "resolved", areas: [
    {sheetId: "sheet-3", range: area(0, 7)}, {sheetId: "sheet-3", range: area(2, 7)},
  ]});
});
