import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import type {CellData} from "@msheet/core/types";
const displayCell = ({input, value, format, source}: Pick<CellData, "input" | "value" | "format" | "source">, locale: string) => formatCellDisplayValue({input, value, format, source}, locale);
const sheetId = "sheet-1";
const range = (row: number, col = 0, endRow = row) => ({start: {row, col}, end: {row: endRow, col}});
const options = {mode: "values" as const, operation: "none" as const, skipBlanks: false, transpose: false};
const rows: [number, string, string, string][] = [
  [45293, "m/d/yyyy", "1/2/2024", "2/1/2024"],
  [45293.125, "m/d/yyyy", "1/2/2024 3:00:00 AM", "2/1/2024 3:00:00"],
  [45293.125, "m/d/yyyy h:mm", "1/2/2024 3:00:00 AM", "2/1/2024 3:00:00"],
  [45293, "m/d/yyyy h:mm", "1/2/2024 12:00:00 AM", "2/1/2024 0:00:00"],
  [0.125, "h:mm", "3:00:00 AM", "3:00:00"],
  [0.12345, "0%", "12.345%", "12,345%"], [0.5, "0.00%", "50%", "50%"], [0.07, "0%", "7%", "7%"],
  [1/3, "0.00", "0.333333333333333", "0,333333333333333"],
  [45293, "General", "45293", "45293"], [45293, "@", "45293", "45293"],
  [0, "m/d/yyyy", "12/30/1899", "30/12/1899"], [1, "m/d/yyyy", "12/31/1899", "31/12/1899"],
  [30, "m/d/yyyy", "1/29/1900", "29/1/1900"], [60, "m/d/yyyy", "2/28/1900", "28/2/1900"],
  [-5, "m/d/yyyy", "-5", "-5"], [2958466, "m/d/yyyy", "2958466", "2958466"],
  [45293, "0;-0;m/d/yyyy", "45293", "45293"], [0.12345, "[Red]0%", "12.345%", "12,345%"],
  [-0.12, "0%;(0%)", "-12%", "-12%"], [0.12, "0%%", "0.12", "0,12"], [0.12, "0,%", "0.12", "0,12"],
  [0.12, "0.00E+00%", "0.12", "0,12"], [0.1234567, "h:mm", "2:57:47 AM", "2:57:47"],
  [0.5, "m/d/yyyy", "12/30/1899 12:00:00 PM", "30/12/1899 12:00:00"],
  [1e-7, "0%", "0.00001%", "0,00001%"],
  [2958466 - 0.4/86400, "m/d/yyyy", "2958465.99999537", "2958465,99999537"],
  [45293 + 0.4/86400, "m/d/yyyy", "1/2/2024", "2/1/2024"],
  [45293 + 0.6/86400, "m/d/yyyy", "1/2/2024 12:00:01 AM", "2/1/2024 0:00:01"],
  [1.5, "h:mm", "12/31/1899 12:00:00 PM", "31/12/1899 12:00:00"],
  [1.0833333333333333, "h:mm", "12/31/1899 2:00:00 AM", "31/12/1899 2:00:00"],
];
it.each(["en-US", "fr-FR"])("format-aware source-less editor table %s", async locale => {
  const r = createWorkbookRuntime({settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}}, error => {throw error;});
  try {
    const writes = rows.map(([value], row) => ({row, col: 0, input: `=${value}`}));
    // Formula spelling uses the configured decimal separator.
    expect((await r.execute({kind: "cells.write", sheetId, writes: writes.map(w => ({...w, input: w.input.replace(".", locale === "fr-FR" ? "," : ".")}))})).status).toBe("committed");
    expect((await r.execute({kind: "cells.format", sheetId, writes: rows.map(([, displayFormat], row) => ({row, col: 2, format: {displayFormat}}))})).status).toBe("committed");
    expect((await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0, 0, rows.length - 1))], targetSheetId: sheetId, targetRange: range(0, 2, rows.length - 1), options})).status).toBe("committed");
    expect(r.snapshot().cells(sheetId, range(0, 2, rows.length - 1))).toHaveLength(31);
    expect(rows.map((_, row) => r.snapshot().cellEditorInput(sheetId, {row, col: 2}))).toEqual(rows.map(row => row[locale === "en-US" ? 2 : 3]));
    if (locale === "en-US") {
      expect([11, 12, 13, 14].map(row => displayCell(r.snapshot().cell(sheetId, {row, col: 2})!, locale))).toEqual(["12/30/1899", "12/31/1899", "1/29/1900", "2/28/1900"]);
    }
    for (const [row, value] of [
      [0, 45293], [1, 45293.125], [2, 45293.125], [3, 45293], [4, 0.125],
      [5, 0.12345], [6, 0.5], [7, 0.07], [11, 0], [13, 30], [29, 1.5], [30, 1.0833333333333333],
    ]) {
      const before = r.snapshot(), coord = {row, col: 2}, cell = before.cell(sheetId, coord)!;
      const display = displayCell(cell, locale);
      expect((await r.execute({kind: "cells.edit", sheetId, ...coord, input: before.cellEditorInput(sheetId, coord)})).status).toBe("committed");
      expect(r.snapshot().cell(sheetId, coord)?.value).toEqual({kind: "number", value});
      expect(displayCell(r.snapshot().cell(sheetId, coord)!, locale)).toBe(display);
      expect(r.snapshot().cell(sheetId, coord)?.format).toEqual(cell.format);
    }
    expect((await r.execute({kind: "cells.edit", sheetId, row: 10, col: 2, input: "45293"})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 10, col: 2})?.value).toBe("45293");
  } finally {r.dispose();}
});
it("Values drops every numeric and temporal source, keeps text/boolean, and restores exact history", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: ["1/2/2024", "12%", "45293", "1.50", "'001", "TRUE"].map((input, row) => ({row, col: 0, input}))});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 2, format: {displayFormat: "m/d/yyyy"}}]});
    const before = r.snapshot(), source = before.captureRange(sheetId, range(0, 0, 5));
    expect(before.cellEditorInput(sheetId, {row: 0, col: 0})).toBe("1/2/2024");
    const result = await r.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(0, 2, 5), options});
    expect(result.status).toBe("committed");
    const after = r.snapshot(), cells = after.cells(sheetId, range(0, 2, 5));
    expect(cells).toHaveLength(6);
    expect(cells.map(({cell}) => cell.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 0.12}, {kind: "number", value: 45293}, {kind: "number", value: 1.5}, "001", true]);
    expect(cells.map(({cell}) => cell.source)).toEqual([undefined, undefined, undefined, undefined, before.cell(sheetId, {row: 4, col: 0})?.source, before.cell(sheetId, {row: 5, col: 0})?.source]);
    expect(cells.map(({row, col}) => after.cellEditorInput(sheetId, {row, col}))).toEqual(["45293", "0.12", "1/2/2024", "1.5", "'001", "TRUE"]);
    expect(cells.slice(0, 2).map(({cell}) => displayCell(cell, "en-US"))).toEqual(["45293", "0.12"]);
    expect(after.document().sheets[sheetId].cells.filter(c => c.col === 2).slice(4).map(c => c.data.content)).toEqual(before.document().sheets[sheetId].cells.filter(c => c.col === 0).slice(4).map(c => c.data.content));
    if (result.status !== "committed") throw Error("Expected commit");
    await r.restore(result.commit.history, "undo"); expect(r.snapshot().document()).toEqual(before.document());
    await r.restore(result.commit.history, "redo"); expect(r.snapshot().document()).toEqual(after.document());
    await r.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 0, col: 4}});
    expect(r.snapshot().cellEditorInput(sheetId, {row: 0, col: 4})).toBe("1/2/2024");
    expect(r.snapshot().cellEditorInput(sheetId, {row: 1, col: 4})).toBe("12%");
  } finally {r.dispose();}
});
it("overflowing percent editor text falls back to A2 and Find remains usable", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect((await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1e308"}]})).status).toBe("committed");
    expect((await r.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {displayFormat: "0%"}}]})).status).toBe("committed");
    expect((await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0))], targetSheetId: sheetId, targetRange: range(0, 2), options})).status).toBe("committed");
    const snapshot = r.snapshot();
    expect(snapshot.cells(sheetId, range(0, 2))).toHaveLength(1);
    expect(snapshot.cell(sheetId, {row: 0, col: 2})?.source).toBeUndefined();
    expect(snapshot.cellEditorInput(sheetId, {row: 0, col: 2})).toBe("1e308");
    expect(snapshot.findCells({query: "unrelated", lookIn: "formulas"})).toEqual([]);
    expect(r.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 1e308});
  } finally {r.dispose();}
});
it.each([
  ["dmy", "2/1/2024"],
  ["ymd", "2024/01/02"],
] as const)("source-less date editor honors en-US %s and commits unchanged", async (dateOrderPreference, input) => {
  const r = createWorkbookRuntime({settings: {locale: "en-US", dateOrderPreference}}, error => {throw error;});
  try {
    expect((await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=45293"}]})).status).toBe("committed");
    expect((await r.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {displayFormat: "m/d/yyyy"}}]})).status).toBe("committed");
    expect((await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0))], targetSheetId: sheetId, targetRange: range(0, 2), options})).status).toBe("committed");
    const before = r.snapshot();
    expect(before.cells(sheetId, range(0, 2))).toHaveLength(1);
    expect(before.cell(sheetId, {row: 0, col: 2})?.source).toBeUndefined();
    expect(before.cellEditorInput(sheetId, {row: 0, col: 2})).toBe(input);
    expect((await r.execute({kind: "cells.edit", sheetId, row: 0, col: 2, input: before.cellEditorInput(sheetId, {row: 0, col: 2})})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 45293});
    expect(r.snapshot().cellEditorInput(sheetId, {row: 0, col: 2})).toBe(input);
  } finally {r.dispose();}
});
it.each(["cell", "row", "column"] as const)("date list validation uses the %s format; General retains the text-versus-value gap", async axis => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1/2/2024"}]});
    expect((await r.execute({kind: "cells.formatRanges", sheetId, ranges: [axis === "cell" ? range(3, 2) : axis === "row"
      ? {start: {row: 3, col: 0}, end: {row: 3, col: 16383}}
      : {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}], format: {displayFormat: "m/d/yyyy"}})).status).toBe("committed");
    await r.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(3, 2), range(0, 3)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["1/2/2024"]}}}});
    const source = r.snapshot().captureRange(sheetId, range(0));
    expect((await r.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(3, 2), options})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 3, col: 2})).toMatchObject({value: {kind: "number", value: 45293}});
    expect(r.snapshot().cell(sheetId, {row: 3, col: 2})?.source).toBeUndefined();
    const sheet = r.snapshot().document().sheets[sheetId];
    expect(sheet.cells).toHaveLength(2);
    expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.cells.find(c => c.row === 3 && c.col === 2)?.data.format).toEqual(axis === "cell" ? {displayFormat: "m/d/yyyy"} : undefined);
    if (axis !== "cell") expect(axis === "row" ? sheet.rowFormats : sheet.columnFormats).toEqual([{start: axis === "row" ? 3 : 2, end: axis === "row" ? 3 : 2, format: {displayFormat: "m/d/yyyy"}}]);
    const before = r.snapshot(), rejected = await r.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(0, 3), options});
    expect(rejected).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(rejected.validation).toHaveLength(1); expect(r.snapshot()).toBe(before);
  } finally {r.dispose();}
});
it("Find and Replace read format-aware text and inherited formats survive percent commits", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=45293"}, {row: 1, col: 0, input: "=0.5"}, {row: 2, col: 0, input: "=0.12345"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}], format: {displayFormat: "0.00%"}});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 16383}}], format: {displayFormat: "m/d/yyyy"}});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {displayFormat: "m/d/yyyy"}}]});
    await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0, 0, 2))], targetSheetId: sheetId, targetRange: range(0, 2, 2), options});
    await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0))], targetSheetId: sheetId, targetRange: range(5, 4), options});
    const before = r.snapshot();
    expect(before.cellEditorInput(sheetId, {row: 5, col: 4})).toBe("1/2/2024");
    expect(before.findCells({query: "1/2/2024", lookIn: "formulas", matchEntireCell: true}).map(m => m.address)).toEqual(["C1", "E6"]);
    expect(before.findCells({query: "45293", lookIn: "formulas", matchEntireCell: true})).toEqual([]);
    expect(before.findCells({query: "12.345%", lookIn: "formulas", matchEntireCell: true}).map(m => m.address)).toEqual(["C3"]);
    const replacements = before.findReplacements({query: "2024", replacement: "2024"});
    expect(replacements).toHaveLength(2);
    expect((await r.execute({kind: "cells.write", sheetId, writes: replacements.map(({match, input}) => ({row: match.row, col: match.col, input}))})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 0, col: 2})?.source).toEqual({kind: "temporal", temporalKind: "date"});
    expect(r.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 45293});
    expect((await r.execute({kind: "cells.edit", sheetId, row: 1, col: 2, input: before.cellEditorInput(sheetId, {row: 1, col: 2})})).status).toBe("committed");
    const after = r.snapshot(), cell = after.cell(sheetId, {row: 1, col: 2})!;
    expect(cell.value).toEqual({kind: "number", value: 0.5});
    expect(displayCell({...cell, format: after.authoredFormat(sheetId, {row: 1, col: 2})}, "en-US")).toBe("50.00%");
    expect(after.document().sheets[sheetId].cells.find(c => c.row === 1 && c.col === 2)?.data.format?.displayFormat).toBeUndefined();
    expect(after.document().sheets[sheetId].columnFormats).toEqual([{start: 2, end: 2, format: {displayFormat: "0.00%"}}]);
  } finally {r.dispose();}
});
it("spill children and arithmetic Values use destination dates while Fill Series keeps numeric seed spelling", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "={0;45293}"}, {row: 0, col: 1, input: "1"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "m/d/yyyy"}}]});
    expect(r.snapshot().cellEditorInput(sheetId, {row: 1, col: 0})).toBe("1/2/2024");
    await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(1))], targetSheetId: sheetId, targetRange: range(4), options});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 4, col: 0, format: {displayFormat: "m/d/yyyy"}}]});
    expect((await r.execute({kind: "range.fill", sheetId, range: range(4, 0, 6), options: {kind: "series", direction: "down", seriesType: "text-number", step: 1}})).status).toBe("committed");
    expect([4, 5, 6].map(row => r.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45294}, {kind: "number", value: 45295}]);
    expect((await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0, 1))], targetSheetId: sheetId, targetRange: range(4), options: {...options, operation: "add"}})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 4, col: 0})?.value).toEqual({kind: "number", value: 45294});
    expect(r.snapshot().cellEditorInput(sheetId, {row: 4, col: 0})).toBe("1/3/2024");
  } finally {r.dispose();}
});
it("authored date and number sources follow later display-format changes", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1/2/2024"}, {row: 1, col: 0, input: "12.50%"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "h:mm"}}, {row: 1, col: 0, format: {displayFormat: "m/d/yyyy"}}]});
    expect(r.snapshot().cellEditorInput(sheetId, {row: 0, col: 0})).toBe("1/2/2024 12:00:00 AM");
    expect(r.snapshot().cellEditorInput(sheetId, {row: 1, col: 0})).toBe("12/30/1899 3:00:00 AM");
    expect(r.snapshot().cells(sheetId, range(0, 0, 1))).toHaveLength(2);
  } finally {r.dispose();}
});

it.each(["row", "column"] as const)("source-less date editor inherits the %s format without a cell format", async axis => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=45293"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [axis === "row"
      ? {start: {row: 3, col: 0}, end: {row: 3, col: 16383}}
      : {start: {row: 0, col: 3}, end: {row: 1048575, col: 3}}], format: {displayFormat: "m/d/yyyy"}});
    expect((await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, range(0))], targetSheetId: sheetId, targetRange: range(3, 3), options})).status).toBe("committed");
    const snapshot = r.snapshot(), sheet = snapshot.document().sheets[sheetId];
    expect(sheet.cells).toHaveLength(2);
    expect(sheet.cells.find(c => c.row === 3 && c.col === 3)?.data.format).toBeUndefined();
    expect(axis === "row" ? sheet.rowFormats : sheet.columnFormats).toEqual([{start: 3, end: 3, format: {displayFormat: "m/d/yyyy"}}]);
    expect(snapshot.cellEditorInput(sheetId, {row: 3, col: 3})).toBe("1/2/2024");
    expect(snapshot.cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 45293});
  } finally {r.dispose();}
});
