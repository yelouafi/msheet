import {expect, it} from "vitest";
import {readOoxmlArchive, readOoxmlPackageGraph} from "@msheet/ooxml";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

it("marks every formula with dynamic metadata, its own address or its spill extent", async () => {
  const seed = createWorkbookRuntime({...options, rows: 20, cols: 10}, error => {throw error;});
  const base = seed.snapshot().document();
  seed.dispose();
  // Explicit literal input avoids the editor's apostrophe normalization.
  const initial = loadWorkbookRuntime({...base, sheets: {...base.sheets,
    "sheet-1": {...base.sheets["sheet-1"], cells: [{row: 0, col: 7, data: {
      content: {kind: "literal", input: "=x", value: "=x", source: {kind: "text"}},
    }}]},
  }}, {...options, resultAgreement: "recompute"}, error => {throw error;});
  expect(initial.status).toBe("loaded");
  if (initial.status !== "loaded") throw new Error(initial.message);
  const runtime = initial.runtime;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 1, input: "1"}, {row: 1, col: 1, input: "2"},
      {row: 2, col: 1, input: "3"}, {row: 3, col: 1, input: "4"}, {row: 4, col: 1, input: "5"},
      {row: 3, col: 2, input: "=SUM(IF(B1:B5>2,B1:B5))"},
      {row: 11, col: 2, input: "=SUM(B1:B5*2)"},
      {row: 0, col: 3, input: "=A1+1"}, {row: 0, col: 0, input: "=SEQUENCE(3)"},
      {row: 0, col: 4, input: "=B1:B5"}, {row: 1, col: 4, input: "obstruction"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document, options);
    expect(exported.warnings).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.warnings).toEqual([]);
    expect(decoded.workbook.sheets).toHaveLength(1);
    const cells = decoded.workbook.sheets[0].cells;
    expect(cells).toHaveLength(14);
    expect(cells.filter(cell => cell.formula)).toHaveLength(5);
    for (const [row, col, expression, reference, value] of [
      [3, 2, "SUM(IF(B1:B5>2,B1:B5))", "C4", {kind: "number", value: 12}],
      [11, 2, "SUM(B1:B5*2)", "C12", {kind: "number", value: 30}],
      [0, 3, "A1+1", "D1", {kind: "number", value: 2}],
      [0, 0, "SEQUENCE(3)", "A1:A3", {kind: "number", value: 1}],
      [0, 4, "B1:B5", "E1", {kind: "error", value: "#SPILL!"}],
    ] as const) {
      expect(cells.find(cell => cell.row === row && cell.col === col)).toEqual({
        row, col, formula: {kind: "dynamic-array", expression, reference}, value,
      });
    }
    expect(cells.find(cell => cell.row === 0 && cell.col === 7)).toEqual({
      row: 0, col: 7, value: {kind: "string", value: "=x"},
    });
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml.match(/ cm="1"/g)).toHaveLength(5);
    expect(xml.match(/<f /g)).toHaveLength(5);
    expect(xml).toContain('<c cm="1" r="C4"><f ref="C4" t="array">SUM(IF(B1:B5&gt;2,B1:B5))</f><v>12</v></c>');
    expect(xml).toContain('<c cm="1" r="C12"><f ref="C12" t="array">SUM(B1:B5*2)</f><v>30</v></c>');
    expect(xml).toContain('<c cm="1" r="E1" t="e"><f ref="E1" t="array">B1:B5</f><v>#SPILL!</v></c>');
    expect(xml).toContain('<c r="H1" t="s"><v>0</v></c>');
    expect(new TextDecoder().decode(archive.parts.get("xl/metadata.xml")))
      .toContain('<dynamicArrayProperties xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" fCollapsed="0" fDynamic="1"/>');
    const graph = readOoxmlPackageGraph(archive);
    expect(graph.contentTypes.overrides.get("xl/metadata.xml"))
      .toBe("application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml");
    const metadataRelationships = graph.relationshipsBySource.get("xl/workbook.xml")!.relationships
      .filter(relationship => relationship.type.endsWith("/sheetMetadata"));
    expect(metadataRelationships).toHaveLength(1);
    expect(metadataRelationships[0].target).toBe("metadata.xml");

    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options, document.results.evaluation);
    expect(imported.warnings).toEqual([]);
    expect(imported.document.results.cells["sheet-1"]).toHaveLength(14);
    const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      const after = loaded.runtime.snapshot();
      // Include blank cells and spill children, not just authored anchors.
      for (let row = 0; row < 20; row++) for (let col = 0; col < 10; col++) {
        const original = before.cell("sheet-1", {row, col}), restored = after.cell("sheet-1", {row, col});
        expect(restored?.input).toEqual(original?.input);
        expect(restored?.value).toEqual(original?.value);
      }
      for (const [row, col] of [[3, 2], [11, 2], [0, 3], [0, 4]]) {
        expect(after.cell("sheet-1", {row, col})?.spill).toBeUndefined();
      }
      expect(after.cell("sheet-1", {row: 0, col: 0})?.spill)
        .toMatchObject({kind: "anchor", width: 1, height: 3});
      expect(runtime.snapshot()).toBe(before);
      expect(before.document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
