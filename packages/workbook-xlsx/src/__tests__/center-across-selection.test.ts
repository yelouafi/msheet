import {expect, it} from "vitest";
import {writeXlsx, readXlsx, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

function fixture(): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}, {alignment: {horizontal: "centerContinuous"}}, {alignment: {horizontal: "center"}}],
    sheets: [{name: "Alignment", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [], cells: [
        {row: 0, col: 0, styleIndex: 1, value: {kind: "string", value: "Title"}},
        {row: 0, col: 1, styleIndex: 1}, {row: 0, col: 2, styleIndex: 2, value: {kind: "number", value: 9}},
      ]}]};
}

it("round-trips cell centerContinuous through XLSX bytes without warnings or conflating ordinary centre", async () => {
  const adapter = new RuntimeWorkbookXlsxAdapter({}), imported = await adapter.import(await writeXlsx(fixture()));
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheets["sheet-1"].cells.map(cell => cell.data.format?.align))
    .toEqual(["centerAcrossSelection", "centerAcrossSelection", "center"]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const exported = await adapter.export(loaded.runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.warnings).toEqual([]);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].cells.map(cell => decoded.workbook.styles[cell.styleIndex!].alignment?.horizontal))
      .toEqual(["centerContinuous", "centerContinuous", "center"]);
    const reopened = await adapter.import(exported.bytes);
    expect(reopened.diagnostics).toEqual([]);
    expect(reopened.document.sheets["sheet-1"].cells.map(cell => cell.data.format?.align))
      .toEqual(["centerAcrossSelection", "centerAcrossSelection", "center"]);
  } finally {loaded.runtime.dispose();}
});

it("imports a centerContinuous dxf with one adapter warning and keeps its CF rule without alignment", async () => {
  const source = fixture();
  const bytes = await writeXlsx({...source, differentialStyles: [{alignment: {horizontal: "centerContinuous"}, font: {bold: true}}],
    sheets: [{...source.sheets[0], conditionalFormats: [{ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}],
      priority: 1, stopIfTrue: false, differentialStyleIndex: 0, condition: {type: "formula", expression: "A1>0"}}]}]});
  const decoded = await readXlsx(bytes);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.differentialStyles).toEqual([{alignment: {horizontal: "centerContinuous"}, font: {bold: true}}]);
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(bytes);
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "conditional-formats", sheetName: "Alignment",
    message: "Conditional-format centerContinuous alignment is approximated by dropping the alignment."}]);
  const rules = imported.document.sheets["sheet-1"].conditionalFormats;
  expect(rules).toHaveLength(1); expect(rules![0].format).toEqual({bold: true});
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().sheet("sheet-1").conditionalFormats).toHaveLength(1);}
  finally {loaded.runtime.dispose();}
});

it.each(["centerContinuous", "empty"] as const)("keeps a %s dxf stop rule ahead of matching bold after load and XLSX resave", async style => {
  const source = fixture(), adapter = new RuntimeWorkbookXlsxAdapter({});
  const ranges = [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}];
  const imported = await adapter.import(await writeXlsx({...source,
    differentialStyles: [style === "empty" ? {} : {alignment: {horizontal: "centerContinuous"}}, {font: {bold: true}}],
    sheets: [{...source.sheets[0], conditionalFormats: [
      {ranges, priority: 1, stopIfTrue: true, differentialStyleIndex: 0, condition: {type: "formula", expression: "C1>0"}},
      {ranges, priority: 2, stopIfTrue: false, differentialStyleIndex: 1, condition: {type: "formula", expression: "C1>0"}},
    ]}],
  }));
  expect(imported.diagnostics).toEqual(style === "empty" ? [] : [{severity: "warning", code: "conditional-formats", sheetName: "Alignment",
    message: "Conditional-format centerContinuous alignment is approximated by dropping the alignment."}]);
  let document = imported.document;
  for (const stage of ["load", "resave"] as const) {
    const rules = document.sheets["sheet-1"].conditionalFormats;
    expect(rules).toHaveLength(2);
    expect(rules!.map(rule => [rule.id, rule.priority, rule.stopIfTrue, rule.format])).toEqual([
      ["xlsx-cf-1", 0, true, {}], ["xlsx-cf-2", 1, undefined, {bold: true}],
    ]);
    expect(rules!.map(rule => rule.condition)).toEqual([
      {type: "formula", formula: "=C1>0"}, {type: "formula", formula: "=C1>0"},
    ]);
    const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot();
      expect(snapshot.sheet("sheet-1").conditionalFormats).toHaveLength(2);
      expect(snapshot.sheet("sheet-1").conditionalFormats![0]).toMatchObject({stopIfTrue: true, format: {}});
      expect(snapshot.format("sheet-1", {row: 0, col: 2}).format?.bold).toBeUndefined();
      if (stage === "load") {
        const exported = await adapter.export(snapshot.document());
        expect(exported.diagnostics).toEqual([]);
        const reopened = await adapter.import(exported.bytes);
        expect(reopened.diagnostics).toEqual([]);
        document = reopened.document;
      }
    } finally {loaded.runtime.dispose();}
  }
});
