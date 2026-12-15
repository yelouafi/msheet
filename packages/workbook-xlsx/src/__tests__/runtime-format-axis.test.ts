import {expect, it} from "vitest";
import {readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, readXlsx, type XlsxCoreStyleRecord} from "@msheet/xlsx";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

const id = "sheet-1", adapter = new RuntimeWorkbookXlsxAdapter();
const area = (row: number, col: number, endRow: number, endCol: number) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const rowFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00", bold: true}}, {start: 6, end: 6, format: {bgColor: "#0000ff"}}];
const columnFormats = [{start: 3, end: 4, format: {bgColor: "#ffff00"}}, {start: 5, end: 5, format: {bgColor: "#ffff00", italic: true}},
  {start: 6, end: 16383, format: {bgColor: "#ffff00"}}];
const record = (row: number, col: number, format: object) => ({row, col,
  data: {content: {kind: "literal", input: "", value: null}, format}});
const cells = [record(2, 0, {bold: true}), record(2, 1, {bold: true}), record(2, 2, {bold: true}),
  record(2, 5, {bold: true, italic: true, bgColor: "#ffff00"}), record(6, 5, {italic: true, bgColor: "#0000ff"})];

const reimportColumnFormats = [{start: 3, end: 4, format: {bgColor: "#ffff00"}},
  {start: 5, end: 5, format: {bgColor: "#ffff00", italic: true, textColor: {kind: "theme", slot: "dk1"}}},
  {start: 6, end: 16383, format: {bgColor: "#ffff00"}}];
const reimportRowFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00", bold: true, textColor: {kind: "theme", slot: "dk1"}}},
  {start: 6, end: 6, format: {bgColor: "#0000ff"}}];
const reimportCells = [record(2, 0, {bold: true, textColor: {kind: "theme", slot: "dk1"}}),
  record(2, 1, {bold: true, textColor: {kind: "theme", slot: "dk1"}}), record(2, 2, {bold: true, textColor: {kind: "theme", slot: "dk1"}}),
  record(2, 5, {bold: true, italic: true, bgColor: "#ffff00", textColor: {kind: "theme", slot: "dk1"}}),
  record(6, 5, {italic: true, bgColor: "#0000ff", textColor: {kind: "theme", slot: "dk1"}})];

it("s4save commands export exactly Excel's three columns, two styled rows and five cells with resolved styles", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, error => {throw error;});
  try {
    for (const [ranges, format] of [
      [[area(0, 3, 1048575, 16383)], {bgColor: "#FFFF00"}],
      [[area(2, 0, 2, 16383)], {bold: true}],
      [[area(6, 0, 6, 16383)], {bgColor: "#0000FF"}],
      [[area(0, 5, 1048575, 5)], {italic: true}],
    ] as const) expect((await runtime.execute({kind: "cells.formatRanges", sheetId: id, ranges, format})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[id];
    expect(sheet.columnFormats).toEqual(columnFormats); expect(sheet.rowFormats).toEqual(rowFormats); expect(sheet.cells).toEqual(cells);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
    const exported = await adapter.export(runtime.snapshot().document()), archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    const columns = [...xml.matchAll(/<col\b[^>]*\/>/g)].map(match => match[0]);
    expect(columns).toHaveLength(3);
    const attr = (text: string, name: string) => text.match(new RegExp(`\\b${name}="([^"]*)"`))?.[1];
    expect(columns.map(column => [attr(column, "min"), attr(column, "max")])).toEqual([["4", "5"], ["6", "6"], ["7", "16384"]]);
    const rows = [...xml.matchAll(/<row\b[^>]*>/g)].map(match => match[0]);
    expect(rows).toHaveLength(2);
    expect(rows.map(row => [attr(row, "r"), attr(row, "customFormat")])).toEqual([["3", "1"], ["7", "1"]]);
    const cellXml = [...xml.matchAll(/<c\b[^>]*>/g)].map(match => match[0]);
    expect(cellXml.map(cell => attr(cell, "r"))).toEqual(["A3", "B3", "C3", "F3", "F7"]);
    const readback = await readXlsx(exported.bytes), styles = readback.workbook.styles;
    const style = (tag: string) => styles[Number(attr(tag, "s") ?? attr(tag, "style"))];
    expect(style(rows[0])).toMatchObject({font: {bold: true}, fillColor: "#ffff00"});
    expect(style(rows[1])).toMatchObject({fillColor: "#0000ff"});
    expect(style(cellXml[0]).font?.bold).toBe(true); expect(style(cellXml[0]).fillColor).toBeUndefined();
    expect(style(cellXml[1])).toEqual(style(cellXml[0])); expect(style(cellXml[2])).toEqual(style(cellXml[0]));
    expect(style(cellXml[3])).toMatchObject({font: {bold: true, italic: true}, fillColor: "#ffff00"});
    expect(style(cellXml[4])).toMatchObject({font: {italic: true}, fillColor: "#0000ff"});
    expect(columns.map(tag => style(tag).fillColor)).toEqual(["#ffff00", "#ffff00", "#ffff00"]);
    expect(style(columns[1]).font?.italic).toBe(true);
    const stylesXml = new TextDecoder().decode(archive.parts.get("xl/styles.xml"));
    expect(stylesXml).toContain('patternType="solid"'); expect(stylesXml).toContain('rgb="FFFFFF00"');
    const imported = await adapter.import(exported.bytes), reimport = imported.document.sheets[id];
    // Separate fonts materialise the raw workbook text default on export (adapter policy).
    expect(reimport.columnFormats).toEqual(reimportColumnFormats);
    expect(reimport.rowFormats).toEqual(reimportRowFormats);
    expect(reimport.cells).toEqual(reimportCells);
  } finally {runtime.dispose();}
});

it("imports a generated literal Excel s4save shape into the same native runs and records", async () => {
  // Excel's saved fonts carry <color theme="1"/>. Leave size/family absent:
  // separate encoder fonts do not inherit its default Calibri 11 fields.
  const styles: XlsxCoreStyleRecord[] = [{}, {fillColor: "#ffff00"},
    {fillColor: "#ffff00", font: {italic: true, color: {kind: "theme", slot: "dk1"}}},
    {fillColor: "#ffff00", font: {bold: true, color: {kind: "theme", slot: "dk1"}}}, {fillColor: "#0000ff"},
    {font: {bold: true, color: {kind: "theme", slot: "dk1"}}},
    {fillColor: "#ffff00", font: {bold: true, italic: true, color: {kind: "theme", slot: "dk1"}}},
    {fillColor: "#0000ff", font: {italic: true, color: {kind: "theme", slot: "dk1"}}}];
  const bytes = await writeOoxmlArchive(encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles, sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, merges: [],
      columns: [{min: 3, max: 4, styleIndex: 1}, {min: 5, max: 5, styleIndex: 2}, {min: 6, max: 16383, styleIndex: 1}],
      rows: [{index: 2, styleIndex: 3}, {index: 6, styleIndex: 4}],
      cells: [{row: 2, col: 0, styleIndex: 5}, {row: 2, col: 1, styleIndex: 5}, {row: 2, col: 2, styleIndex: 5},
        {row: 2, col: 5, styleIndex: 6}, {row: 6, col: 5, styleIndex: 7}],
    }]}));
  const imported = await adapter.import(bytes), sheet = imported.document.sheets[id];
  expect(sheet.columnFormats).toEqual(reimportColumnFormats);
  expect(sheet.rowFormats).toEqual(reimportRowFormats);
  expect(sheet.cells).toEqual(reimportCells);
});
