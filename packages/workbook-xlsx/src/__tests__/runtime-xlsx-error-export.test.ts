import {readOoxmlArchive} from "@msheet/ooxml";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {expect, it} from "vitest";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxArrayCells: 10}};
it("omits non-classic formula caches and recalculates spill, cycle and resource-limit errors on import", async () => {
  const runtime = createWorkbookRuntime({...options, rows: 10, cols: 10}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=SEQUENCE(2)"}, {row: 1, col: 0, input: "blocked"},
      {row: 0, col: 2, input: "=C1"}, {row: 0, col: 4, input: "=SEQUENCE(11)"},
      {row: 0, col: 6, input: "=1/0"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    for (const [col, type] of [[0, "#SPILL!"], [2, "#CYCLE!"], [4, "#CALC!"], [6, "#DIV/0!"]] as const)
      expect(before.cell("sheet-1", {row: 0, col})?.value).toMatchObject({kind: "error", type});
    expect(document.results.cells["sheet-1"]).toHaveLength(5);
    const exported = await serializeRuntimeXlsxWorkbook(document, options);
    expect(exported.warnings).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml.match(/<c\b/g)).toHaveLength(5);
    expect(xml).toContain('<c cm="1" r="A1"><f ref="A1" t="array">_xlfn.SEQUENCE(2)</f></c>');
    expect(xml).toContain('<c cm="1" r="C1"><f ref="C1" t="array">C1</f></c>');
    expect(xml).toContain('<c cm="1" r="E1"><f ref="E1" t="array">_xlfn.SEQUENCE(11)</f></c>');
    expect(xml).toContain('<c cm="1" r="G1" t="e"><f ref="G1" t="array">1/0</f><v>#DIV/0!</v></c>');
    expect(new TextDecoder().decode(archive.parts.get("xl/workbook.xml"))).toContain('fullCalcOnLoad="1"');
    const raw = await readXlsx(exported.bytes);
    expect(raw.workbook.sheets).toHaveLength(1);
    expect(raw.workbook.sheets[0].cells).toHaveLength(5);
    for (const col of [0, 2, 4]) expect(raw.workbook.sheets[0].cells.find(cell => cell.col === col)?.value).toBeUndefined();
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options, document.results.evaluation);
    expect(imported.warnings).toEqual([]);
    expect(imported.document.results.cells["sheet-1"]).toHaveLength(5);
    for (const [col, type] of [[0, "#SPILL!"], [2, "#CYCLE!"], [4, "#CALC!"], [6, "#DIV/0!"]] as const)
      expect(imported.document.results.cells["sheet-1"].find(cell => cell.row === 0 && cell.col === col)?.data.value)
        .toMatchObject({kind: "error", type});
    expect(runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
  } finally {runtime.dispose();}
});
it("exports literal non-classic errors as inline text with one counted warning per sheet", async () => {
  const seed = createWorkbookRuntime({rows: 10, cols: 10}, error => {throw error;});
  expect((await seed.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
  const base = seed.snapshot().document();
  seed.dispose();
  const content = (type: "#CYCLE!" | "#CALC!" | "#SPILL!" | "#DIV/0!") => ({
    content: {kind: "literal" as const, input: type, value: {kind: "error" as const, type}},
  });
  const loaded = loadWorkbookRuntime({...base, sheetOrder: ["sheet-1", "sheet-2"], sheets: {
    "sheet-1": {...base.sheets["sheet-1"], cells: [
      {row: 4, col: 4, data: content("#CYCLE!")}, {row: 5, col: 4, data: content("#CALC!")},
      {row: 6, col: 4, data: content("#DIV/0!")},
    ]},
    "sheet-2": {...base.sheets["sheet-2"], cells: [{row: 0, col: 0, data: content("#SPILL!")}]},
  }}, {resultAgreement: "recompute"}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    const before = loaded.runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    expect(exported.warnings).toEqual([
      {code: "unsupported-content", sheetName: "Sheet1", message: "2 cell(s) with error values Excel does not recognize were exported as text (for example E5)."},
      {code: "unsupported-content", sheetName: "Other", message: "1 cell(s) with error values Excel does not recognize were exported as text (for example A1)."},
    ]);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml.match(/<c\b/g)).toHaveLength(3);
    expect(xml).toContain('<c r="E5" t="inlineStr"><is><t xml:space="preserve">#CYCLE!</t></is></c>');
    expect(xml).toContain('<c r="E6" t="inlineStr"><is><t xml:space="preserve">#CALC!</t></is></c>');
    expect(xml).toContain('<c r="E7" t="e"><v>#DIV/0!</v></c>');
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes);
    expect(imported.warnings).toEqual([]);
    expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(imported.document.sheets["sheet-1"].cells).toHaveLength(3);
    expect(imported.document.sheets["sheet-1"].cells.map(cell => cell.data.content)).toEqual([
      {kind: "literal", input: "#CYCLE!", value: "#CYCLE!", source: {kind: "text"}},
      {kind: "literal", input: "#CALC!", value: "#CALC!", source: {kind: "text"}},
      {kind: "literal", input: "#DIV/0!", value: {kind: "error", type: "#DIV/0!"}},
    ]);
    expect(imported.document.sheets["sheet-2"].cells).toHaveLength(1);
    expect(imported.document.sheets["sheet-2"].cells[0].data.content).toEqual({kind: "literal", input: "#SPILL!", value: "#SPILL!", source: {kind: "text"}});
    expect(loaded.runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
  } finally {loaded.runtime.dispose();}
});
it("still imports Excel non-classic t=e literal errors", async () => {
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}], sheets: [{
    name: "Excel", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
    rows: [], columns: [], merges: [], cells: [{row: 0, col: 0, value: {kind: "error", value: "#SPILL!"}}],
  }]});
  const imported = await parseRuntimeXlsxWorkbook(bytes);
  expect(imported.warnings).toEqual([]);
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-1"].cells[0].data.content)
    .toEqual({kind: "literal", input: "#SPILL!", value: {kind: "error", type: "#SPILL!"}});
});
