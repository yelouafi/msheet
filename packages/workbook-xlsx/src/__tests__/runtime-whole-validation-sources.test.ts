import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const id = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture(formulas: string[], hyperlink = false) {
  const rt = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    expect((await rt.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    expect((await rt.execute({kind: "sheet.create", name: "My Sheet"})).status).toBe("committed");
    expect((await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: "x"}, {row: 49, col: 2, input: "y"}]})).status).toBe("committed");
    for (let i = 0; i < formulas.length; i++) expect((await rt.execute({kind: "dataValidation.create", sheetId: id, definition: {
      ranges: [area(i, 0)], condition: {kind: "list", source: {kind: "literal", values: ["seed"]}}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const archive = await readOoxmlArchive((await serializeRuntimeXlsxWorkbook(rt.snapshot().document())).bytes);
    const parts = new Map(archive.parts), path = "xl/worksheets/sheet1.xml";
    let index = 0;
    let xml = new TextDecoder().decode(parts.get(path)).replace(/<formula1>[\s\S]*?<\/formula1>/g, () => `<formula1>${formulas[index++]}</formula1>`);
    expect(index).toBe(formulas.length);
    if (hyperlink) xml = xml.replace('</worksheet>', '<hyperlinks><hyperlink ref="B1" location="#Sheet1!C:C"/></hyperlinks></worksheet>');
    parts.set(path, new TextEncoder().encode(xml));
    return writeOoxmlArchive(createOoxmlPackage(parts));
  } finally {rt.dispose();}
}

it("X1 X2 X3 imports DV-only axis sources, exports axis literals and round trips equal without grid growth", async () => {
  const input = await fixture(["$C:$C", "Sheet2!$C:$C", "'My Sheet'!$5:$5", "$C:$E", "C:E", "3:5", "1:1048576", "A:XFD"]);
  const imported = await parseRuntimeXlsxWorkbook(input), sheet = imported.document.sheets[id];
  expect(imported.warnings).toEqual([]);
  expect(Object.values(imported.document.sheets).map(sheet => [sheet.gridRows, sheet.gridCols])).toEqual([[100, 26], [100, 26], [100, 26]]);
  expect(sheet.dataValidationRules).toHaveLength(8);
  const sources = sheet.dataValidationRules!.map(rule => rule.condition);
  expect(sources).toEqual([
    {kind: "list", source: {kind: "reference", formula: "=$C:$C"}, formulaAnchor: {row: 0, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "=Sheet2!$C:$C"}, formulaAnchor: {row: 1, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "='My Sheet'!$5:$5"}, formulaAnchor: {row: 2, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "=$C:$E"}, formulaAnchor: {row: 3, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "=$C:$E"}, formulaAnchor: {row: 4, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "=$3:$5"}, formulaAnchor: {row: 5, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "=$1:$1048576"}, formulaAnchor: {row: 6, col: 0}},
    {kind: "list", source: {kind: "reference", formula: "=$1:$1048576"}, formulaAnchor: {row: 7, col: 0}},
  ]);
  const output = await serializeRuntimeXlsxWorkbook(imported.document);
  expect(output.warnings).toEqual([]);
  const raw = await readXlsx(output.bytes);
  expect(raw.workbook.sheets).toHaveLength(3);
  expect(raw.workbook.sheets[0].dataValidations).toHaveLength(8);
  expect(raw.workbook.sheets[0].dataValidations!.map(rule => rule.formula1)).toEqual([
    "$C:$C", "$C:$E", "$C:$E", "$3:$5", "$1:$1048576", "$1:$1048576", "Sheet2!$C:$C", "'My Sheet'!$5:$5",
  ]);
  const reopened = await parseRuntimeXlsxWorkbook(output.bytes);
  expect(reopened.warnings).toEqual([]);
  expect(reopened.document.sheets[id].dataValidationRules).toHaveLength(8);
  // x14 cross-sheet records follow standard records in OOXML. Compare rule
  // meaning by its disjoint target, independently of generated import IDs.
  const normalized = (rules: NonNullable<typeof sheet.dataValidationRules>) => rules.map(({id: _id, ...rule}) => rule)
    .sort((a, b) => a.ranges[0].start.row - b.ranges[0].start.row);
  expect(normalized(reopened.document.sheets[id].dataValidationRules!)).toEqual(normalized(sheet.dataValidationRules!));
});

it("X4 mixed source remains unsupported and X6 whole hyperlink stays unsupported", async () => {
  const imported = await parseRuntimeXlsxWorkbook(await fixture(["C:C5"], true));
  expect(imported.document.sheets[id].dataValidationRules ?? []).toEqual([]);
  expect(imported.warnings.map(warning => warning.message)).toEqual([
    "An unsupported formula-based validation list source was not imported.",
    "A worksheet hyperlink with an unsupported internal location was not imported.",
  ]);
  const rt = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(rt.status).toBe("loaded"); if (rt.status !== "loaded") throw Error(rt.message);
  try {expect(rt.runtime.snapshot().cell(id, {row: 0, col: 1})?.hyperlink).toBeUndefined();} finally {rt.runtime.dispose();}
});

it("X5 imports and exports finite past-grid sources and clips their list without growing the grid", async () => {
  const imported = await parseRuntimeXlsxWorkbook(await fixture(["$C$1:$C$500"]));
  expect(imported.warnings).toEqual([]);
  const sheet = imported.document.sheets[id];
  expect(sheet.gridRows).toBe(100);
  expect(sheet.dataValidationRules).toHaveLength(1);
  expect(sheet.dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$C$1:$C$500"}, formulaAnchor: {row: 0, col: 0}});
  const loaded = loadWorkbookRuntime(imported.document, {calculationLimits: {maxMaterializedCells: 500}}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["x", "y"]});} finally {loaded.runtime.dispose();}
  const output = await serializeRuntimeXlsxWorkbook(imported.document);
  expect(output.warnings).toEqual([]);
  const raw = await readXlsx(output.bytes);
  expect(raw.workbook.sheets).toHaveLength(3);
  expect(raw.workbook.sheets[0].dataValidations).toHaveLength(1);
  expect(raw.workbook.sheets[0].dataValidations![0].formula1).toBe("$C$1:$C$500");
});

it.each([
  ["$E:$C", area(0, 2, 1048575, 4), "$C:$E"],
  ["$9:$5", area(4, 0, 8, 16383), "$5:$9"],
] as const)("X1 normalizes reversed axis %s on import and export", async (formula, _range, exported) => {
  const imported = await parseRuntimeXlsxWorkbook(await fixture([formula]));
  expect(imported.warnings).toEqual([]);
  expect(imported.document.sheets[id].gridRows).toBe(100);
  expect(imported.document.sheets[id].gridCols).toBe(26);
  expect(imported.document.sheets[id].dataValidationRules).toHaveLength(1);
  expect(imported.document.sheets[id].dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: `=${exported}`}, formulaAnchor: {row: 0, col: 0}});
  const output = await serializeRuntimeXlsxWorkbook(imported.document);
  expect(output.warnings).toEqual([]);
  const raw = await readXlsx(output.bytes);
  expect(raw.workbook.sheets).toHaveLength(3);
  expect(raw.workbook.sheets[0].dataValidations).toHaveLength(1);
  expect(raw.workbook.sheets[0].dataValidations![0].formula1).toBe(exported);
});
