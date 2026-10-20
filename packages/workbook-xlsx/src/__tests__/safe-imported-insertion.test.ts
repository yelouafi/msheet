import type {Immutable} from "@msheet/core/owned-data";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {readXlsx} from "@msheet/xlsx";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result;
}
function load(document: unknown) {
  const result = loadWorkbookRuntime(document, options, error => {throw error;});
  expect(result.status).toBe("loaded"); if (result.status !== "loaded") throw Error(JSON.stringify(result));
  return result.runtime;
}

it("preserves all 474 Reigate IDs and 8562 original cells through row/column growth, history, native and XLSX continued editing", async () => {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  const bytes = new Uint8Array(await readFile(new URL("../../test-data/imported-insertion/reigate-assets.xlsx", import.meta.url)));
  const xlsx = new RuntimeWorkbookXlsxAdapter(options), native = new RuntimeMsheetFormatAdapter(options);
  const original = (await xlsx.import(bytes)).document, runtime = load(original), id = original.sheetOrder[0];
  const originals = original.sheets[id].cells;
  expect(originals).toHaveLength(8562);
  const ids = originals.filter(cell => cell.col === 1 && cell.row > 0).sort((a, b) => a.row - b.row).map(cell => cell.data.content);
  expect(ids).toHaveLength(474); expect(new Set(ids.map(content => content.kind === "literal" ? content.value : null)).size).toBe(474);
  const preserved = (document: Immutable<WorkbookDocument>, columnOffset: number) => {
    const cells = new Map(document.sheets[id].cells.map(cell => [`${cell.row},${cell.col}`, cell.data]));
    for (const cell of originals) expect(cells.get(`${cell.row >= 2 ? cell.row + 1 : cell.row},${cell.col + columnOffset}`)).toEqual(cell.data);
    expect(document.sheets[id].cells.filter(cell => cell.col === 1 + columnOffset && cell.row > 0 && cell.row !== 2).sort((a, b) => a.row - b.row).map(cell => cell.data.content)).toEqual(ids);
  };
  try {
    expect(runtime.snapshot().sheet(id)).toMatchObject({rows: 483, columns: 26});
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 22, input: "Banstead assets"}, {row: 1, col: 22, input: '=COUNTIF(H2:H482,"Banstead")'}]});
    expect(runtime.snapshot().cell(id, {row: 1, col: 22})?.value).toEqual({kind: "number", value: 74});
    const before = runtime.snapshot().document();
    const inserted = await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 2, count: 1});
    const grown = runtime.snapshot().document();
    expect(grown.sheets[id]).toMatchObject({gridRows: 484, gridCols: 26}); expect(grown.sheets[id].cells).toHaveLength(8564);
    preserved(grown, 0);
    expect(runtime.snapshot().cell(id, {row: 483, col: 0})?.input).toBe("Returned 474 rows (from 1 to 474) of 556 rows.");
    expect(runtime.snapshot().cell(id, {row: 1, col: 22})).toMatchObject({input: '=COUNTIF(H2:H483,"Banstead")', value: {kind: "number", value: 74}});
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(grown);
    const column = await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis: "column", operation: "insert", index: 0, count: 1});
    const columns = runtime.snapshot().document(); preserved(columns, 1);
    expect(columns.sheets[id]).toMatchObject({gridRows: 484, gridCols: 27});
    expect(runtime.snapshot().cell(id, {row: 1, col: 23})).toMatchObject({input: '=COUNTIF(I2:I483,"Banstead")', value: {kind: "number", value: 74}});
    await runtime.restore(column.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(grown);
    await runtime.restore(column.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(columns);
    await runtime.restore(column.commit.history, "undo");
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 0, input: "777000001"}, {row: 2, col: 1, input: "MSHEET-PILOT"}, {row: 2, col: 2, input: "Pilot test asset"}, {row: 2, col: 7, input: "Banstead"}]});
    preserved(runtime.snapshot().document(), 0);
    expect(runtime.snapshot().cell(id, {row: 1, col: 22})?.value).toEqual({kind: "number", value: 75});
    const saved = await native.export(runtime.snapshot().document()), reopened = await native.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(reopened.diagnostics).toEqual([]); expect(reopened.document).toEqual(runtime.snapshot().document());
    const nativeRuntime = load(reopened.document);
    try {
      await commit(nativeRuntime, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 7, input: "Redhill"}]});
      expect(nativeRuntime.snapshot().cell(id, {row: 1, col: 22})?.value).toEqual({kind: "number", value: 74});
      const external = await xlsx.export(nativeRuntime.snapshot().document()), decoded = await readXlsx(external.bytes);
      const sheet = decoded.workbook.sheets[0];
      expect(sheet.cells.find(cell => cell.row === 483 && cell.col === 0)?.value).toEqual({kind: "string", value: "Returned 474 rows (from 1 to 474) of 556 rows."});
      expect(sheet.cells.find(cell => cell.row === 1 && cell.col === 22)?.formula).toMatchObject({expression: 'COUNTIF(H2:H483,"Banstead")'});
      const xlsxRuntime = load((await xlsx.import(external.bytes)).document);
      try {
        expect(xlsxRuntime.snapshot().sheet(id)).toMatchObject({rows: 484, columns: 26});
        preserved(xlsxRuntime.snapshot().document(), 0);
        await commit(xlsxRuntime, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 7, input: "Banstead"}]});
        expect(xlsxRuntime.snapshot().cell(id, {row: 1, col: 22})?.value).toEqual({kind: "number", value: 75});
      } finally {xlsxRuntime.dispose();}
    } finally {nativeRuntime.dispose();}
  } finally {runtime.dispose();}
}, 30000);

it("native retains exact grown blank tails while XLSX normalizes dimensions to owner extents", async () => {
  const runtime = createWorkbookRuntime({rows: 200, cols: 30, ...options}, () => {}), native = new RuntimeMsheetFormatAdapter(options), xlsx = new RuntimeWorkbookXlsxAdapter(options);
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "7"}, {row: 0, col: 0, input: "=B2*2"}]});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 1, count: 2});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 1, count: 2});
    const document = runtime.snapshot().document();
    const saved = await native.import((await native.export(document)).bytes);
    expect(saved.document).toEqual(document); expect(saved.document.sheets["sheet-1"]).toMatchObject({gridRows: 202, gridCols: 32});
    const external = await xlsx.import((await xlsx.export(document)).bytes);
    expect(external.document.sheets["sheet-1"]).toMatchObject({gridRows: 100, gridCols: 26});
    for (const reopened of [saved.document, external.document]) {
      const loaded = load(reopened);
      try {
        expect(loaded.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("=D4*2");
        await commit(loaded, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 3, input: "9"}]});
        expect(loaded.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 18});
      } finally {loaded.dispose();}
    }
  } finally {runtime.dispose();}
});

it("reopens grown XLSX owner, record and formula positions without changing the extent contract", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, ...options}, () => {}), xlsx = new RuntimeWorkbookXlsxAdapter(options);
  const id = "sheet-1";
  try {
    for (const command of [
      {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"}, {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"}, {row: 99, col: 25, input: "footer"}, {row: 0, col: 4, input: "=B2*2"}]},
      {kind: "name.setRange", name: "Amounts", sheetId: id, start: {row: 1, col: 1}, end: {row: 2, col: 1}},
      {kind: "table.create", sheetId: id, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      {kind: "cells.merge", sheetId: id, range: {start: {row: 5, col: 5}, end: {row: 6, col: 6}}, mode: "all", coveredContent: "discard"},
      {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 99, col: 25}}], condition: {type: "formula", formula: "=B2>0"}, format: {bold: true}}},
      {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 1, col: 3}, end: {row: 99, col: 3}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}},
      {kind: "sheet.setDimensions", sheetId: id, axis: "row", writes: [{index: 99, size: 60}]},
      {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 25, size: 120}]},
      {kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 25, hidden: true}]},
      {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 0, count: 1},
      {kind: "sheet.spliceAxis", sheetId: id, axis: "column", operation: "insert", index: 0, count: 1},
    ] as const) await commit(runtime, command);
    const exported = await xlsx.export(runtime.snapshot().document());
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].cells.find(cell => cell.row === 1 && cell.col === 5)?.formula).toMatchObject({expression: "C3*2"});
    const document = (await xlsx.import(exported.bytes)).document, sheet = document.sheets[id];
    expect(sheet).toMatchObject({gridRows: 101, gridCols: 27, rowHeights: {100: 60}, columnWidths: {26: 120}, hiddenColumns: {26: true}});
    expect(Object.values(document.tables)).toHaveLength(1);
    expect(Object.values(document.tables)[0].range).toEqual({start: {row: 1, col: 1}, end: {row: 3, col: 2}});
    expect(Object.values(document.namedRanges)).toHaveLength(1);
    expect(Object.values(document.namedRanges)[0]).toMatchObject({start: {row: 2, col: 2}, end: {row: 3, col: 2}});
    expect(Object.values(sheet.merges)).toEqual([{start: {row: 6, col: 6}, end: {row: 7, col: 7}}]);
    // Existing XLSX policy expands historical relative CF bindings into explicit
    // single-cell records; preserve that policy and check its complete membership.
    expect(sheet.conditionalFormats).toHaveLength(2475);
    const rules = sheet.conditionalFormats!;
    expect(new Set(rules.map(rule => `${rule.ranges[0].start.row},${rule.ranges[0].start.col}`)).size).toBe(2475);
    for (const rule of rules) {
      expect(rule.ranges).toHaveLength(1);
      expect(rule.ranges[0].end).toEqual(rule.ranges[0].start);
      expect(rule.ranges[0].start.row).toBeGreaterThanOrEqual(2); expect(rule.ranges[0].start.row).toBeLessThanOrEqual(100);
      expect(rule.ranges[0].start.col).toBeGreaterThanOrEqual(2); expect(rule.ranges[0].start.col).toBeLessThanOrEqual(26);
    }
    expect(rules.find(rule => rule.ranges[0].start.row === 2 && rule.ranges[0].start.col === 2)?.condition).toEqual({type: "formula", formula: "=C3>0"});
    expect(rules.find(rule => rule.ranges[0].start.row === 100 && rule.ranges[0].start.col === 26)?.condition).toEqual({type: "formula", formula: "=AA101>0"});
    expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.dataValidationRules![0].ranges).toEqual([{start: {row: 2, col: 4}, end: {row: 100, col: 4}}]);
    const reopened = load(document);
    try {
      expect(reopened.snapshot().cell(id, {row: 100, col: 26})?.input).toBe("footer");
      await commit(reopened, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 2, input: "9"}]});
      expect(reopened.snapshot().cell(id, {row: 1, col: 5})?.value).toEqual({kind: "number", value: 18});
    } finally {reopened.dispose();}
  } finally {runtime.dispose();}
});
