import type {Immutable} from "@msheet/core/owned-data";
import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {readOoxmlArchive, tokenizeXml} from "@msheet/ooxml";
import {readXlsx} from "@msheet/xlsx";
import {loadWorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const decoder = new TextDecoder();
function sharedTypes(bytes: Uint8Array) {
  return [...tokenizeXml(bytes)].flatMap(t => t.type === "start-element" && t.name.localName === "sharedItems"
    ? [Object.fromEntries(t.attributes.map(a => [a.name.localName, a.value]))] : []);
}

async function companionDocument(): Promise<WorkbookDocument> {
  const fsModule = "node:fs/promises", cryptoModule = "node:crypto";
  const {readFile} = await import(fsModule), {createHash} = await import(cryptoModule);
  const bytes = await readFile(new URL("../../test-data/pivot-export-repair/fixed-style-companion-document.json", import.meta.url));
  expect(createHash("sha256").update(bytes).digest("hex")).toBe("93afd8a89223a5181c14436fd9e11bf915c6c5c00aa4f58ba64b82f71a54b305");
  const document = JSON.parse(decoder.decode(bytes));
  // Retain the independent historical archive/hash; present its authored input
  // in the current schema without its four obsolete empty result maps.
  const {filteredRows, ...results} = document.results;
  expect(filteredRows).toEqual({"sheet-1": {}, "sheet-2": {}, "sheet-3": {}, "sheet-4": {}});
  return {...document, results};
}

it("writes the original ordinary two-row two-measure companion view parts exactly", async () => {
  const document = await companionDocument();
  expect(Object.keys(document.pivotTables)).toEqual(["pivot-1", "pivot-2", "pivot-3"]);
  const out = await serializeRuntimeXlsxWorkbook(document);
  expect(out.warnings).toEqual(["lightGreen", "mediumGreen", "none"].map(sheetName => ({code: "pivot-tables", message: "Repeated PivotTable item labels are materialized but normalize to Excel's default label layout in the semantic definition.", sheetName})));
  const pkg = await readOoxmlArchive(out.bytes);
  const views = [...pkg.parts].filter(([name]) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(name));
  expect(views).toHaveLength(3);
  for (const {part, name, cacheId, style} of [
    {part: "xl/pivotTables/pivotTable1.xml", name: "Report0", cacheId: "1", style: "MsheetPivotLightGreen"},
    {part: "xl/pivotTables/pivotTable2.xml", name: "Report1", cacheId: "2", style: "MsheetPivotMediumGreen"},
    {part: "xl/pivotTables/pivotTable3.xml", name: "Report2", cacheId: "3", style: "MsheetPivotNone"},
  ]) {
    // The disabled-axis item lists follow the independent Excel oracle; all
    // other literal bytes pin this original companion's ordinary export shape.
    expect(decoder.decode(pkg.parts.get(part))).toBe(`<?xml version="1.0" encoding="UTF-8"?><pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" cacheId="${cacheId}" colGrandTotals="1" compact="0" compactData="0" createdVersion="3" dataCaption="Values" minRefreshableVersion="3" name="${name}" outline="0" outlineData="0" rowGrandTotals="1" updatedVersion="8" useAutoFormatting="1"><location firstDataCol="2" firstDataRow="1" firstHeaderRow="0" ref="A1:D6"/><pivotFields count="4"><pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="2"><item x="0"/><item x="1"/></items></pivotField><pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="2"><item x="0"/><item x="1"/></items></pivotField><pivotField dataField="1" defaultSubtotal="0" showAll="0"/><pivotField dataField="1" defaultSubtotal="0" showAll="0"/></pivotFields><rowFields count="2"><field x="0"/><field x="1"/></rowFields><colFields count="1"><field x="-2"/></colFields><dataFields count="2"><dataField fld="2" name="Sales total" numFmtId="0" showDataAs="normal" subtotal="sum"/><dataField fld="3" name="Units total" numFmtId="0" showDataAs="normal" subtotal="sum"/></dataFields><pivotTableStyleInfo name="${style}" showColHeaders="1" showColStripes="1" showLastColumn="0" showRowHeaders="1" showRowStripes="1"/></pivotTableDefinition>`);
  }
});

it.each([
  {name: "all off", subtotals: [] as {fieldId: string; mode: "automatic"}[], indexes: []},
  {name: "mixed", subtotals: [{fieldId: "region", mode: "automatic" as const}], indexes: [0]},
])("preserves $name subtotal semantics through companion export and import", async ({subtotals, indexes}) => {
  const loaded = loadWorkbookRuntime(await companionDocument(), {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    if (indexes.length > 0) {
      for (const report of Object.values(runtime.snapshot().document().pivotTables)) {
        expect(await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: report.id, definition: {...report.definition, subtotals}}]})).toMatchObject({status: "committed"});
      }
    }
    const before = runtime.snapshot(), document = before.document();
    expect(Object.values(document.pivotTables).map(p => p.definition.subtotals)).toEqual([subtotals, subtotals, subtotals]);
    const out = await serializeRuntimeXlsxWorkbook(document);
    const raw = await readXlsx(out.bytes);
    const reports = raw.workbook.sheets.flatMap(s => s.pivotTables ?? []);
    expect(reports).toHaveLength(3);
    expect(reports.map(p => p.subtotalFieldIndexes)).toEqual([indexes, indexes, indexes]);
    const imported = await parseRuntimeXlsxWorkbook(out.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.warnings).toEqual([]);
    const importedReports = Object.values(imported.document.pivotTables);
    expect(importedReports).toHaveLength(3);
    expect(importedReports.map(p => p.definition.subtotals)).toEqual(indexes.length === 0 ? [[], [], []] : [
      [{fieldId: "xlsx-pivot-source-1:field:1", mode: "automatic"}],
      [{fieldId: "xlsx-pivot-source-2:field:1", mode: "automatic"}],
      [{fieldId: "xlsx-pivot-source-3:field:1", mode: "automatic"}],
    ]);
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("retains the original binary exports and the exact minimal versus companion repair evidence", async () => {
  const fsModule = "node:fs/promises", cryptoModule = "node:crypto";
  const {readFile} = await import(fsModule), {createHash} = await import(cryptoModule);
  for (const [name, sha] of [
    ["original-theme-slice-unrepaired.xlsx", "c19ac5ccbbf66c229fcbb7893ad192ca140db487b3b6470e1a394c51ae8a1a17"],
    ["baseline-099309fe-unrepaired.xlsx", "15654e20bb22b2f1de4953727a8a8f7ec3928accde7bf3e588a095cb3a8434f2"],
    ["current-1e74632f-unrepaired.xlsx", "5c5334b2fe3953475fa8041c56321278b58fa64c4b7a122b3cea10480ed3c224"],
  ]) {
    const bytes = await readFile(new URL(`../../test-data/pivot-export-repair/${name}`, import.meta.url));
    expect(createHash("sha256").update(bytes).digest("hex")).toBe(sha);
  }
  for (const name of ["baseline-repair.xml", "current-repair.xml"]) {
    const xml = await readFile(new URL(`../../test-data/pivot-export-repair/${name}`, import.meta.url), "utf8");
    expect(xml.match(/Repaired Records: [^<]+/g)).toEqual(["Repaired Records: PivotTable report from /xl/pivotCache/pivotCacheDefinition1.xml part (PivotTable cache)"]);
  }
  const companion = await readFile(new URL("../../test-data/pivot-export-repair/original-companion-repair.xml", import.meta.url), "utf8");
  expect(companion.match(/Repaired Records: [^<]+/g)).toEqual([
    "Repaired Records: PivotTable report from /xl/pivotCache/pivotCacheDefinition1.xml part (PivotTable cache)",
    "Repaired Records: PivotTable report from /xl/pivotCache/pivotCacheDefinition2.xml part (PivotTable cache)",
    "Repaired Records: PivotTable report from /xl/pivotCache/pivotCacheDefinition3.xml part (PivotTable cache)",
    "Repaired Records: PivotTable report from /xl/pivotTables/pivotTable1.xml part (PivotTable view)",
    "Repaired Records: PivotTable report from /xl/pivotTables/pivotTable2.xml part (PivotTable view)",
    "Repaired Records: PivotTable report from /xl/pivotTables/pivotTable3.xml part (PivotTable view)",
  ]);
});

it("repairs the original minimal export metadata without changing other package parts, native bytes or history", async () => {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const native = new RuntimeMsheetFormatAdapter({});
  const commit = async (command: WorkbookCommand) => expect(await s.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
    await commit({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}],
        style: {styleId: "mediumGreen", showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true}}});
    const before = s.snapshot(), doc = before.workbook.document(), nativeBefore = await native.export(doc);
    const out = await serializeRuntimeXlsxWorkbook(doc);
    expect(out.warnings).toEqual([{code: "pivot-tables", message: "Repeated PivotTable item labels are materialized but normalize to Excel's default label layout in the semantic definition.", sheetName: "Sheet1"}]);
    const pkg = await readOoxmlArchive(out.bytes);
    expect(sharedTypes(pkg.parts.get("xl/pivotCache/pivotCacheDefinition1.xml")!)).toEqual([{count: "1", containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1", containsInteger: "1"}]);
    const fsModule = "node:fs/promises", cryptoModule = "node:crypto";
    const {readFile} = await import(fsModule), {createHash} = await import(cryptoModule);
    const original = await readFile(new URL("../../test-data/pivot-export-repair/current-1e74632f-unrepaired.xlsx", import.meta.url));
    expect(createHash("sha256").update(original).digest("hex")).toBe("5c5334b2fe3953475fa8041c56321278b58fa64c4b7a122b3cea10480ed3c224");
    const old = await readOoxmlArchive(original);
    expect([...pkg.parts.keys()].sort()).toEqual([...old.parts.keys()].sort());
    for (const [name, bytes] of old.parts) {
      if (name === "xl/pivotCache/pivotCacheDefinition1.xml") {
        expect(decoder.decode(pkg.parts.get(name))).toBe(decoder.decode(bytes).replace('containsNonDate="1" containsNumber="1" count="1"', 'containsInteger="1" containsNumber="1" containsSemiMixedTypes="0" containsString="0" count="1"'));
      } else expect(pkg.parts.get(name), name).toEqual(bytes);
    }
    expect(s.snapshot()).toBe(before);
    expect((await native.export(s.snapshot().workbook.document())).bytes).toEqual(nativeBefore.bytes);
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "25"}]});
    const edited = s.snapshot();
    expect(edited.workbook.cell("sheet-1", {row: 1, col: 6})?.value).toEqual({kind: "number", value: 10});
    const ids = Object.keys(doc.pivotTables);
    expect(ids).toHaveLength(1);
    await commit({kind: "pivot.refresh", pivotIds: ids});
    const refreshed = s.snapshot(), nativeAfter = await native.export(refreshed.workbook.document());
    expect(refreshed.workbook.cell("sheet-1", {row: 1, col: 6})?.value).toEqual({kind: "number", value: 25});
    expect(refreshed.history.undoDepth).toBe(edited.history.undoDepth + 1);
    // Exporting an old snapshot after refresh must retain its captured records.
    expect((await serializeRuntimeXlsxWorkbook(doc)).bytes).toEqual(out.bytes);
    expect((await readXlsx((await serializeRuntimeXlsxWorkbook(edited.workbook.document())).bytes)).workbook.pivotCaches?.[0].records).toEqual([[{kind: "number", value: 10}]]);
    expect((await readXlsx((await serializeRuntimeXlsxWorkbook(refreshed.workbook.document())).bytes)).workbook.pivotCaches?.[0].records).toEqual([[{kind: "number", value: 25}]]);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(edited.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(doc);
    expect((await native.export(s.snapshot().workbook.document())).bytes).toEqual(nativeBefore.bytes);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(edited.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(refreshed.workbook.document());
    expect((await native.export(s.snapshot().workbook.document())).bytes).toEqual(nativeAfter.bytes);
    const reopened = await native.import(nativeAfter.bytes);
    expect(reopened.document).toEqual(refreshed.workbook.document());
    expect((await serializeRuntimeXlsxWorkbook(reopened.document)).bytes).toEqual((await serializeRuntimeXlsxWorkbook(refreshed.workbook.document())).bytes);
  } finally {s.dispose();}
});

it.each([
  {name: "date", inputs: ["2026-10-21", "2026-10-22"], values: ["2026-10-21T00:00:00.000Z", "2026-10-22T00:00:00.000Z"], types: {count: "2", containsSemiMixedTypes: "0", containsNonDate: "0", containsDate: "1", containsString: "0"}},
  {name: "date/blank", inputs: ["2026-10-21", ""], values: ["2026-10-21T00:00:00.000Z", undefined], types: {count: "2", containsNonDate: "0", containsDate: "1", containsString: "0", containsBlank: "1"}},
  {name: "date-time", inputs: ["2026-10-21 12:30", "2026-10-22 09:15"], values: ["2026-10-21T12:30:00.000Z", "2026-10-22T09:15:00.000Z"], types: {count: "2", containsSemiMixedTypes: "0", containsNonDate: "0", containsDate: "1", containsString: "0"}},
])("exports current $name row fields with numeric totals and refreshable records", async ({inputs, values, types}) => {
  const s = createWorkbookSession({rows: 20, cols: 12}, error => {throw error;});
  const commit = async (command: WorkbookCommand) => expect(await s.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [["When", "Amount"], [inputs[0], "10"], [inputs[1], "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "sheet.create", name: "Report"});
    await commit({kind: "pivot.create", name: "Date totals", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["when", "amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["when"], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}});
    const before = s.snapshot(), out = await serializeRuntimeXlsxWorkbook(before.workbook.document());
    expect(out.warnings).toEqual([]);
    const pkg = await readOoxmlArchive(out.bytes);
    expect(sharedTypes(pkg.parts.get("xl/pivotCache/pivotCacheDefinition1.xml")!)).toEqual([types, {count: "2", containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1", containsInteger: "1"}]);
    const raw = await readXlsx(out.bytes);
    expect(raw.workbook.pivotCaches).toHaveLength(1);
    expect(raw.workbook.pivotCaches![0].fields).toHaveLength(2);
    expect(raw.workbook.sheets[1].pivotTables).toMatchObject([{
      rowFieldIndexes: [0], columnFieldIndexes: [], reportFieldIndexes: [],
      dataFields: [{fieldIndex: 1, name: "Total", aggregation: "sum"}],
    }]);
    expect(raw.workbook.pivotCaches![0].records).toEqual([[{kind: "date", value: values[0]}, {kind: "number", value: 10}], [values[1] ? {kind: "date", value: values[1]} : undefined, {kind: "number", value: 20}]]);
    expect(before.workbook.cell("sheet-2", {row: 3, col: 1})?.value).toEqual({kind: "number", value: 30});
    const imported = await parseRuntimeXlsxWorkbook(out.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.warnings).toEqual([]);
    expect(Object.keys(imported.document.pivotTables)).toHaveLength(1);
    expect(Object.values(imported.document.pivotTables)[0].definition).toMatchObject({
      rowFieldIds: ["xlsx-pivot-source-1:field:1"], columnFieldIds: [],
      measures: [{sourceFieldId: "xlsx-pivot-source-1:field:2", summarizeBy: "sum"}],
    });
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 3, col: 1})?.value).toEqual({kind: "number", value: 30});
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "25"}]})).toMatchObject({status: "committed"});
      expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: Object.keys(imported.document.pivotTables)})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 3, col: 1})?.value).toEqual({kind: "number", value: 45});
    } finally {loaded.runtime.dispose();}
    expect(s.snapshot()).toBe(before);
  } finally {s.dispose();}
});


it.each([
  {kind: "minimal", beforeSha: "8d4d3b0030c2d146b53bc4b42689539d89c9cfcb82c90e9dd36b3f36faabe7c3", afterSha: "64709568cead2688b103896c5ecfad8f82a7d206a4f39d79eb4ad3856b7f6d4d", names: ["Amount"], total: 25, refreshedTotal: 40, col: 0},
  {kind: "numeric-rows", beforeSha: "875a8989b114a4f3bd53017bf25681d1f5bedcf0f7bf0e6b0d83f4c0689ebdfd", afterSha: "9ed020671ca464de0bc7e2b82ca0b097d7aade196958d33ecaa1e225f17cf978", names: ["Group", "Amount"], total: 75, refreshedTotal: 90, col: 1},
  {kind: "date-rows", beforeSha: "1ee90e155e142d585f60f2e8a7036544b0391b4f18a6cf22a46842c89bcc4926", afterSha: "831ca73e25f00b3f5e4db3eec64a6e0f09e3b619a411120aa2f6e5ef6a057ab3", names: ["When", "Amount"], total: 75, refreshedTotal: 90, col: 1},
])("continues actual Excel $kind AFTER fields, source, manual refresh, native and history", async ({kind, beforeSha, afterSha, names, total, refreshedTotal, col}) => {
  const fsModule = "node:fs/promises", cryptoModule = "node:crypto";
  const {readFile} = await import(fsModule), {createHash} = await import(cryptoModule);
  const original = await readFile(new URL(`../../test-data/pivot-export-repair/production-${kind}.xlsx`, import.meta.url));
  expect(createHash("sha256").update(original).digest("hex")).toBe(beforeSha);
  const bytes = await readFile(new URL(`../../test-data/pivot-export-repair/production-${kind}-excel-resaved.xlsx`, import.meta.url));
  expect(createHash("sha256").update(bytes).digest("hex")).toBe(afterSha);
  const raw = await readXlsx(bytes);
  expect(raw.workbook.pivotCaches).toHaveLength(1);
  expect(raw.workbook.pivotCaches![0].fields.map(f => f.name)).toEqual(names);
  expect(raw.workbook.pivotCaches![0].records).toHaveLength(kind === "minimal" ? 1 : 3);
  expect(raw.workbook.pivotCaches![0].records![0][col]).toEqual({kind: "number", value: 25});
  if (kind === "date-rows") expect(raw.workbook.pivotCaches![0].records).toEqual([
    [{kind: "date", value: "2026-10-21T00:00:00"}, {kind: "number", value: 25}],
    [{kind: "date", value: "2026-10-21T00:00:00"}, {kind: "number", value: 20}],
    [{kind: "date", value: "2026-10-22T00:00:00"}, {kind: "number", value: 30}],
  ]);
  const views = raw.workbook.sheets.flatMap(s => s.pivotTables ?? []);
  expect(views).toHaveLength(1);
  expect(views[0]!.dataFields).toHaveLength(1);
  expect(views[0]).toMatchObject({rowFieldIndexes: kind === "minimal" ? [] : [0], columnFieldIndexes: [], reportFieldIndexes: [], dataFields: [{fieldIndex: col, aggregation: "sum"}]});
  const imported = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(imported.warnings).toEqual([
    {code: "dimensions-approximated", message: "Excel column widths and row heights are converted approximately.", sheetName: "Sheet1"},
    {code: "dimensions-approximated", message: "Excel column widths and row heights are converted approximately.", sheetName: "Pivot 1"},
  ]);
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
  const reports = Object.values(imported.document.pivotTables);
  expect(reports).toHaveLength(1);
  const report = reports[0]!, source = imported.document.pivotSources[report.sourceId]!;
  expect(Object.keys(imported.document.pivotSources)).toHaveLength(1);
  expect(source).toMatchObject({sheetId: "sheet-1", refreshPolicy: "manual"});
  if (source.kind !== "range") throw Error("Expected a range source.");
  expect(source.fieldIds).toHaveLength(kind === "minimal" ? 1 : 2);
  expect(report.definition.rowFieldIds).toEqual(kind === "minimal" ? [] : [source.fieldIds[0]]);
  expect(report.definition.columnFieldIds).toEqual([]);
  expect(report.definition.measures).toHaveLength(1);
  expect(report.definition.measures).toMatchObject([{sourceFieldId: source.fieldIds[col], summarizeBy: "sum"}]);
  const result = imported.document.results.pivots[report.id]!;
  expect(result.fields.map(f => f.name)).toEqual(names);
  expect(result.result.cells.map(c => c.value)).toEqual(kind === "minimal" ? [{kind: "number", value: 25}] : [{kind: "number", value: 45}, {kind: "number", value: 30}, {kind: "number", value: 75}]);
  const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const s = loaded.session, native = new RuntimeMsheetFormatAdapter({});
  const totalAt = (doc: Immutable<WorkbookDocument>) => {
    const cells = doc.results.pivots[report.id]!.result.cells;
    expect(cells).toHaveLength(kind === "minimal" ? 1 : 3);
    const totals = cells.filter(c => c.coordinates.row.length === 0 && c.coordinates.column.length === 0);
    expect(totals).toHaveLength(1);
    return totals[0]!.value;
  };
  try {
    const before = s.snapshot(), beforeDoc = before.workbook.document(), beforeNative = await native.export(beforeDoc);
    expect(before.workbook.cell("sheet-1", {row: 1, col})?.value).toEqual({kind: "number", value: 25});
    expect(totalAt(beforeDoc)).toEqual({kind: "number", value: total});
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col, input: "40"}]})).toMatchObject({status: "committed"});
    const edited = s.snapshot(), editedDoc = edited.workbook.document();
    expect(edited.workbook.cell("sheet-1", {row: 1, col})?.value).toEqual({kind: "number", value: 40});
    expect(totalAt(editedDoc)).toEqual({kind: "number", value: total});
    expect(await s.execute({kind: "pivot.refresh", pivotIds: [report.id]})).toMatchObject({status: "committed"});
    const refreshed = s.snapshot(), afterDoc = refreshed.workbook.document();
    expect(totalAt(afterDoc)).toEqual({kind: "number", value: refreshedTotal});
    expect(refreshed.history.undoDepth).toBe(edited.history.undoDepth + 1);
    expect(totalAt(beforeDoc)).toEqual({kind: "number", value: total});
    expect((await native.export(beforeDoc)).bytes).toEqual(beforeNative.bytes);
    const afterNative = await native.export(afterDoc);
    expect((await native.import(afterNative.bytes)).document).toEqual(afterDoc);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(editedDoc);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(beforeDoc);
    expect((await native.export(s.snapshot().workbook.document())).bytes).toEqual(beforeNative.bytes);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(editedDoc);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(afterDoc);
    expect((await native.export(s.snapshot().workbook.document())).bytes).toEqual(afterNative.bytes);
  } finally {s.dispose();}
});
