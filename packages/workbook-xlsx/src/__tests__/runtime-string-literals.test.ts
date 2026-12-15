import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {readOoxmlArchive} from "@msheet/ooxml";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";
import {lowerLegacyCellFormula} from "../runtime-xlsx-legacy-formulas";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const sheetId = "sheet-1";
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  expect((await runtime.execute(command)).status).toBe("committed");
}
function load(document: Parameters<typeof loadWorkbookRuntime>[0]) {
  const result = loadWorkbookRuntime(document, options, error => {throw error;});
  expect(result.status).toBe("loaded");
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}

it("preserves Excel string literals through entry, native save/reload, and XLSX export/import", async () => {
  const runtime = createWorkbookRuntime({...options, rows: 10, cols: 10}, () => {});
  const formula = '="a""b"&"c\\d"';
  const check = (snapshot: WorkbookSnapshot) => {
    expect(snapshot.sheets).toHaveLength(1);
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(1);
    expect(snapshot.cell(sheetId, {row: 0, col: 0})).toMatchObject({input: formula, value: 'a"bc\\d'});
  };
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: formula}]});
    check(runtime.snapshot());
    const native = new RuntimeMsheetFormatAdapter(options);
    const saved = await native.export(runtime.snapshot().document());
    expect(saved.diagnostics).toEqual([]);
    const reopened = await native.import(saved.bytes);
    expect(reopened.diagnostics).toEqual([]);
    const restored = load(reopened.document);
    try {
      check(restored.snapshot());
      const exported = await serializeRuntimeXlsxWorkbook(restored.snapshot().document(), options);
      expect(exported.warnings).toEqual([]);
      const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options);
      expect(imported.warnings).toEqual([]);
      const final = load(imported.document);
      try {check(final.snapshot());} finally {final.dispose();}
    } finally {restored.dispose();}
  } finally {runtime.dispose();}
});

it("round-trips CF contains and DV inline lists containing quotes and backslashes", async () => {
  const runtime = createWorkbookRuntime({...options, rows: 10, cols: 10}, () => {});
  const check = (snapshot: WorkbookSnapshot) => {
    expect(snapshot.document().sheets[sheetId].conditionalFormats).toHaveLength(2);
    expect(snapshot.document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect(snapshot.format(sheetId, {row: 0, col: 0}).format?.bold).toBe(true);
    expect(snapshot.format(sheetId, {row: 1, col: 0}).format?.bold).not.toBe(true);
    expect(snapshot.format(sheetId, {row: 0, col: 0}).format?.italic).toBe(true);
    expect(snapshot.format(sheetId, {row: 1, col: 0}).format?.italic).not.toBe(true);
    expect(snapshot.dataValidation(sheetId, {row: 0, col: 1})?.list).toEqual({values: ['a"b\\c', 'other']});
  };
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: 'prefix a"b\\c suffix'}, {row: 1, col: 0, input: 'a"bc'},
    ]});
    const ranges = [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}];
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges, condition: {type: "text", operator: "contains", value: 'a"b\\c'}, format: {bold: true},
    }});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges, condition: {type: "formula", formula: '=ISNUMBER(SEARCH("a""b\\c",A1))'}, format: {italic: true},
    }});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}],
      condition: {kind: "list", source: {kind: "literal", values: ['a"b\\c', 'other']}}, allowBlank: true, invalidBehavior: "reject",
    }});
    check(runtime.snapshot());
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(), options);
    expect(exported.warnings).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml).toContain('SEARCH("a""b\\c",A1)');
    expect(xml).toContain('<formula1>"a""b\\c,other"</formula1>');
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options);
    expect(imported.warnings).toEqual([]);
    const restored = load(imported.document);
    try {
      check(restored.snapshot());
      await commit(restored, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: 'a"b\\c'}]});
      expect(restored.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toBe('a"b\\c');
    } finally {restored.dispose();}
  } finally {runtime.dispose();}
});

it("keeps the full source span of doubled-quote arguments during legacy XLSX lowering", () => {
  expect(lowerLegacyCellFormula('=CONCATENATE("a""b\\c",A1:A3)')).toBe('=CONCATENATE("a""b\\c",@(A1:A3))');
});
