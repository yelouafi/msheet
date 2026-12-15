import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive, readOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, readXlsx, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {parseXlsxWorkbook, serializeXlsxWorkbook} from "../xlsx-codec";

async function dateFixture() {
  const source: XlsxCoreWorkbookRecord = {
    dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}, {}, {}, {}],
    sheets: [{name: "Dates", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [], cells: [
        {row: 0, col: 0, styleIndex: 1, value: {kind: "number", value: 44927.5}},
        {row: 1, col: 0, styleIndex: 2, value: {kind: "number", value: 44927.5}},
        {row: 2, col: 0, styleIndex: 3, value: {kind: "number", value: 44927.5}},
      ]}],
  };
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  parts.set("xl/styles.xml", new TextEncoder().encode(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="m/d/yyyy"/></numFmts><fonts count="1"><font/></fonts><fills count="2"><fill/><fill/></fills><borders count="1"><border/></borders><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="22"/><xf numFmtId="164"/></cellXfs></styleSheet>`));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

it("imports short-date identities, displays a four-digit year, and keeps custom dates distinct on re-export", async () => {
  const adapter = new RuntimeWorkbookXlsxAdapter({}), imported = await adapter.import(await dateFixture());
  expect(imported.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect(snapshot.sheets).toHaveLength(1);
    expect(imported.document.sheets["sheet-1"].cells).toHaveLength(3);
    const date = snapshot.cell("sheet-1", {row: 0, col: 0})!;
    expect(date).toMatchObject({value: {kind: "number", value: 44927.5}, source: {kind: "temporal", temporalKind: "date"}, format: {displayFormat: "m/d/yy"}});
    if (!date.value || typeof date.value !== "object" || date.value.kind !== "number") throw Error("Expected numeric date");
    expect(formatCellDisplayValue({input: date.input, value: date.value, format: date.format}, "en-US")).toBe("1/1/2023");
    expect(snapshot.cell("sheet-1", {row: 1, col: 0})).toMatchObject({source: {kind: "temporal", temporalKind: "date-time"}, format: {displayFormat: "m/d/yy h:mm"}});
    expect(snapshot.cell("sheet-1", {row: 2, col: 0})?.format?.displayFormat).toBe("m/d/yyyy");
    const exported = await adapter.export(snapshot.document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].cells).toHaveLength(3);
    const styles = decoded.workbook.sheets[0].cells.map(cell => decoded.workbook.styles[cell.styleIndex!]);
    expect(styles).toEqual([{numberFormat: "m/d/yy", numberFormatId: 14}, {numberFormat: "m/d/yy h:mm", numberFormatId: 22}, {numberFormat: "m/d/yyyy"}]);
    const again = await adapter.import(exported.bytes);
    expect(again.diagnostics).toEqual([]);
    expect(again.document.sheets["sheet-1"].cells.map(cell => cell.data.format?.displayFormat)).toEqual(["m/d/yy", "m/d/yy h:mm", "m/d/yyyy"]);
  } finally {loaded.runtime.dispose();}
});

it("exports a typed date entry-stamped format as built-in 14", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2023-01-01"}]})).toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot(), date = snapshot.cell("sheet-1", {row: 0, col: 0})!;
    expect(date.source).toEqual({kind: "temporal", temporalKind: "date"});
    expect(date.format).toEqual({displayFormat: "m/d/yy"});
    expect(date.value).toEqual({kind: "number", value: 44927});
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(snapshot.document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets[0].cells).toHaveLength(1);
    expect(decoded.workbook.styles[decoded.workbook.sheets[0].cells[0].styleIndex!]).toEqual({numberFormat: "m/d/yy", numberFormatId: 14});
  } finally {runtime.dispose();}
});

it.each([
  {displayFormat: "m/d/yy", expectedStyle: {numberFormat: "m/d/yy", numberFormatId: 14}, dxfId: 14},
  {displayFormat: "m/d/yy h:mm", expectedStyle: {numberFormat: "m/d/yy h:mm", numberFormatId: 22}, dxfId: 14},
  {displayFormat: "mm-dd-yy", expectedStyle: {numberFormat: "mm-dd-yy"}, dxfId: 14},
  {displayFormat: "m/d/yyyy", expectedStyle: {numberFormat: "m/d/yyyy"}, dxfId: 14},
])("exports the cell format $displayFormat with short-date policy and a regional DXF", async ({displayFormat, expectedStyle, dxfId}) => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "44927.5"}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {displayFormat}}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=TRUE"}, format: {displayFormat: "m/d/yy"},
    }})).toMatchObject({status: "committed"});
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets[0].cells).toHaveLength(1);
    const style = decoded.workbook.styles[decoded.workbook.sheets[0].cells[0].styleIndex!];
    expect(style).toEqual(expectedStyle);
    expect(decoded.workbook.differentialStyles).toEqual([{numberFormat: "m/d/yy", numberFormatId: 14}]);
    const pkg = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    expect(xml).toContain(`<dxf><numFmt formatCode="m/d/yy" numFmtId="${dxfId}"/></dxf>`);
  } finally {runtime.dispose();}
});

it.each([{id: 14, code: "m/d/yy", invariant: "m/d/yy"}, {id: 22, code: "m/d/yy h:mm", invariant: "m/d/yy h:mm"}])("round trips a Pivot measure using built-in $id without a custom-format warning", async ({id, code, invariant}) => {
  const runtime = createWorkbookRuntime({}, () => {}), adapter = new RuntimeWorkbookXlsxAdapter({});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "44927.5"}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 0, col: 3},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "date", caption: "Latest", sourceFieldId: "date", summarizeBy: "max", displayFormat: code}]},
    })).toMatchObject({status: "committed"});
    const exported = await adapter.export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets[0].pivotTables).toHaveLength(1);
    expect(decoded.workbook.sheets[0].pivotTables![0].dataFields).toEqual([{fieldIndex: 0, name: "Latest", aggregation: "max", displayFormat: invariant, numberFormatId: id, valueCalculation: "normal"}]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const pivots = Object.values(imported.document.pivotTables);
    expect(pivots).toHaveLength(1);
    expect(pivots[0].definition.measures).toHaveLength(1);
    expect(pivots[0].definition.measures[0].displayFormat).toBe(code);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const again = await adapter.export(loaded.runtime.snapshot().document());
      expect(again.diagnostics).toEqual([]);
      const result = await readXlsx(again.bytes);
      expect(result.workbook.sheets[0].pivotTables).toHaveLength(1);
      expect(result.workbook.sheets[0].pivotTables![0].dataFields).toEqual([{fieldIndex: 0, name: "Latest", aggregation: "max", displayFormat: invariant, numberFormatId: id, valueCalculation: "normal"}]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each([
  {displayFormat: "m/d/yy", numberFormat: "m/d/yy", numberFormatId: 14, withBorder: false},
  {displayFormat: "0.00", numberFormat: "0.00", numberFormatId: 2, withBorder: false},
  {displayFormat: "m/d/yy", numberFormat: "m/d/yy", numberFormatId: 14, withBorder: true},
  {displayFormat: "0.00", numberFormat: "0.00", numberFormatId: 2, withBorder: true},
])("exports materialized Pivot $displayFormat as built-in $numberFormatId with border=$withBorder", async ({displayFormat, numberFormat, numberFormatId, withBorder}) => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "44927.5"},
    ]})).toMatchObject({status: "committed"});
    if (withBorder) {
      expect(await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [
        {row: 1, col: 4, side: "bottom", style: {color: "#ff0000", width: 1, lineStyle: "solid"}},
      ]})).toMatchObject({status: "committed"});
    }
    expect(await runtime.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 0, col: 3},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false,
        measures: [{id: "date", caption: "Latest", sourceFieldId: "date", summarizeBy: "max", displayFormat}]},
    })).toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot();
    expect(snapshot.cell("sheet-1", {row: 1, col: 4})).toMatchObject({
      value: {kind: "number", value: 44927.5}, format: {displayFormat},
    });
    const initial = await new RuntimeWorkbookXlsxAdapter({}).export(snapshot.document());
    expect(initial.diagnostics).toEqual([]);
    const bridge = await parseXlsxWorkbook(initial.bytes);
    expect(bridge.warnings).toEqual([]);
    // The codec materializes Pivot output itself. Only the source cells and
    // independent border edges remain in this adapter-owned fixture.
    expect(Object.keys(bridge.document.sheets["sheet-1"].cells)).toEqual(["0,0", "1,0"]);
    const exported = await serializeXlsxWorkbook(bridge.document);
    expect(exported.warnings).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    const outputs = decoded.workbook.sheets[0].cells.filter(cell => cell.col >= 3 && cell.value?.kind === "number");
    expect(outputs).toHaveLength(1);
    expect(outputs[0]).toMatchObject({row: 1, col: 4, value: {kind: "number", value: 44927.5}});
    expect(decoded.workbook.styles[outputs[0].styleIndex!]).toEqual({
      numberFormat, numberFormatId,
      ...(withBorder ? {border: {bottom: {style: "thin", color: "#ff0000"}}} : {}),
    });
    const pkg = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    expect(xml).not.toContain("<numFmt ");
    const xfs = xml.match(/<cellXfs\b[^>]*>(.*?)<\/cellXfs>/)?.[1].match(/<xf\b[^>]*\/>/g) ?? [];
    expect(xfs).toHaveLength(withBorder ? 4 : 2);
    expect(xfs[outputs[0].styleIndex!]).toContain(`numFmtId="${numberFormatId}"`);
  } finally {runtime.dispose();}
});


it("round trips regional DXF identities alongside ordinary built-in 14 and 22 cell styles", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "44927.5"}, {row: 1, col: 0, input: "44927.5"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, format: {displayFormat: "m/d/yy"}},
      {row: 1, col: 0, format: {displayFormat: "m/d/yy h:mm"}},
    ]})).toMatchObject({status: "committed"});
    for (const displayFormat of ["mm-dd-yy", "m/d/yy", "m/d/yy h:mm"]) {
      expect(await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
        condition: {type: "formula", formula: "=TRUE"}, format: {displayFormat},
      }})).toMatchObject({status: "committed"});
    }
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].cells).toHaveLength(2);
    expect(decoded.workbook.sheets[0].cells.map(cell => decoded.workbook.styles[cell.styleIndex!])).toEqual([
      {numberFormat: "m/d/yy", numberFormatId: 14},
      {numberFormat: "m/d/yy h:mm", numberFormatId: 22},
    ]);
    expect(decoded.workbook.sheets[0].conditionalFormats).toHaveLength(3);
    expect(decoded.workbook.differentialStyles).toEqual([
      {numberFormat: "mm-dd-yy"}, {numberFormat: "m/d/yy", numberFormatId: 14}, {numberFormat: "m/d/yy h:mm", numberFormatId: 22},
    ]);
    const pkg = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    expect(xml.match(/<dxf>.*?<\/dxf>/g)).toEqual([
      '<dxf><numFmt formatCode="mm-dd-yy" numFmtId="164"/></dxf>',
      '<dxf><numFmt formatCode="m/d/yy" numFmtId="14"/></dxf>',
      '<dxf><numFmt formatCode="m/d/yy h:mm" numFmtId="22"/></dxf>',
    ]);
    const imported = await new RuntimeWorkbookXlsxAdapter({}).import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheets["sheet-1"].conditionalFormats?.map(rule => rule.format.displayFormat)).toEqual(["mm-dd-yy", "m/d/yy", "m/d/yy h:mm"]);
  } finally {runtime.dispose();}
});

it("imports a custom definition of id 22 literally for cell and Pivot formats", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), adapter = new RuntimeWorkbookXlsxAdapter({});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "44927.5"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
      {row: 1, col: 0, format: {displayFormat: "m/d/yy h:mm"}},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 0, col: 3},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false,
        measures: [{id: "date", caption: "Latest", sourceFieldId: "date", summarizeBy: "max", displayFormat: "m/d/yy h:mm"}]},
    })).toMatchObject({status: "committed"});
    const exported = await adapter.export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const pkg = await readOoxmlArchive(exported.bytes), parts = new Map(pkg.parts);
    const xml = new TextDecoder().decode(parts.get("xl/styles.xml"));
    parts.set("xl/styles.xml", new TextEncoder().encode(xml.replace(/(<styleSheet[^>]*>)/,
      '$1<numFmts count="1"><numFmt numFmtId="22" formatCode="yyyy.mm.dd"/></numFmts>')));
    const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
    const cells = imported.document.sheets["sheet-1"].cells.filter(cell => cell.row === 1 && cell.col === 0);
    expect(cells).toHaveLength(1);
    expect(cells[0].data.format?.displayFormat).toBe("yyyy.mm.dd");
    const pivots = Object.values(imported.document.pivotTables);
    expect(pivots).toHaveLength(1);
    expect(pivots[0].definition.measures.map(measure => measure.displayFormat)).toEqual(["yyyy.mm.dd"]);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.format?.displayFormat).toBe("yyyy.mm.dd");
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each(["mm-dd-yy", "m/d/yyyy"])("exports a literal custom Pivot measure %s as General with the existing warning", async displayFormat => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "44927.5"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 0, col: 3},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false,
        measures: [{id: "date", caption: "Latest", sourceFieldId: "date", summarizeBy: "max", displayFormat}]},
    })).toMatchObject({status: "committed"});
    const document = runtime.snapshot().document();
    const pivots = Object.values(document.pivotTables);
    expect(pivots).toHaveLength(1);
    expect(pivots[0].definition.measures.map(measure => measure.displayFormat)).toEqual([displayFormat]);
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(document);
    expect(exported.diagnostics).toEqual([{severity: "warning", code: "pivot-tables", sheetName: "Sheet1",
      message: "A custom PivotTable measure format is preserved in materialized cells but uses General in the semantic definition."}]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].pivotTables).toHaveLength(1);
    expect(decoded.workbook.sheets[0].pivotTables![0].dataFields).toEqual([
      {fieldIndex: 0, name: "Latest", aggregation: "max", valueCalculation: "normal"},
    ]);
    expect(decoded.workbook.styles.filter(style => style.numberFormat === displayFormat)).toEqual([{numberFormat: displayFormat}]);
    const pkg = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(pkg.parts.get("xl/pivotTables/pivotTable1.xml"));
    expect([...xml.matchAll(/<dataField\b[^>]*numFmtId="(\d+)"/g)].map(match => match[1])).toEqual(["0"]);
  } finally {runtime.dispose();}
});
