import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1", coord = {row: 0, col: 0};
const range = (endRow = 0) => ({start: coord, end: {row: endRow, col: 0}});
const cases = [
  ["45293", "m/d/yy", "1/2/2024", "2/1/2024"],
  ["45293", "m/d/yy h:mm", "1/2/2024 12:00:00 AM", "2/1/2024 0:00:00"],
  ["45293.125", "m/d/yyyy", "1/2/2024 3:00:00 AM", "2/1/2024 3:00:00"],
  ["0.125", "h:mm", "3:00:00 AM", "3:00:00"],
  ["1.5", "h:mm", "12/31/1899 12:00:00 PM", "31/12/1899 12:00:00"],
  ["-5", "m/d/yyyy", "-5", "-5"],
  ["30", "m/d/yyyy", "1/29/1900", "29/1/1900"],
  ["2958466", "m/d/yyyy", "2958466", "2958466"],
  ["0.12345", "0%", "12.345%", "12,345%"],
  ["0.5", "0.00%", "50%", "50%"],
  ["1/2/2024", "0.00", "45293", "45293"],
  ["1/2/2024", "d-mmm-yy", "1/2/2024", "2/1/2024"],
  ["1/2/2024", "h:mm", "1/2/2024 12:00:00 AM", "2/1/2024 0:00:00"],
  ["50%", undefined, "50%", "50%"],
  ["50%", "0.00", "0.5", "0,5"],
  ["1.50%", undefined, "1.5%", "1,5%"],
  ["1.50", "0.00", "1.5", "1,5"],
  ["1.50", "General", "1.5", "1,5"],
  ["1.50", "@", "1.5", "1,5"],
  ["1.50", "#,##0", "1.5", "1,5"],
  ["1.50", "$0.00", "1.5", "1,5"],
] as const;

it.each(["en-US", "fr-FR"])("typed literals derive editor text from the current format in %s", async locale => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect((await r.execute({kind: "cells.write", sheetId, writes: cases.map(([input], row) => ({row, col: 0, input}))})).status).toBe("committed");
    expect((await r.execute({kind: "cells.format", sheetId, writes: cases.flatMap(([, displayFormat], row) => displayFormat ? [{row, col: 0, format: {displayFormat}}] : [])})).status).toBe("committed");
    await r.execute({kind: "workbook.setSettings", settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}});
    const before = r.snapshot(), document = before.document();
    expect(before.cells(sheetId, range(20))).toHaveLength(21);
    expect(cases.map((_, row) => before.cellEditorInput(sheetId, {row, col: 0}))).toEqual(cases.map(c => c[locale === "en-US" ? 2 : 3]));
    expect(before.cell(sheetId, {row: 15, col: 0})?.format).toEqual({displayFormat: "0.00%"});
    expect(r.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
    // A number entered before @ remains numeric until recommitted as text.
    expect(before.cell(sheetId, {row: 18, col: 0})?.value).toEqual({kind: "number", value: 1.5});
    expect((await r.execute({kind: "cells.edit", sheetId, row: 18, col: 0, input: before.cellEditorInput(sheetId, {row: 18, col: 0})})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 18, col: 0})?.value).toBe(locale === "fr-FR" ? "1,5" : "1.5");
  } finally {r.dispose();}
});

it.each(["en-US", "fr-FR"])("General temporal input becomes numeric while number spelling and nonnumeric sources stay unchanged in %s", async locale => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: ["1/2/2024", "1.50", "=45293", "'45293", "TRUE", "=1/0"].map((input, row) => ({row, col: 0, input}))});
    await r.execute({kind: "cells.clearFormatting", sheetId, ranges: [range(1)]});
    await r.execute({kind: "cells.format", sheetId, writes: [2, 3, 4, 5].map(row => ({row, col: 0, format: {displayFormat: "m/d/yyyy"}}))});
    await r.execute({kind: "workbook.setSettings", settings: {locale, functionLanguage: locale === "fr-FR" ? "fr" : "en", decimalSeparator: locale === "fr-FR" ? "," : "."}});
    const before = r.snapshot();
    expect(before.cells(sheetId, range(5))).toHaveLength(6);
    expect(before.authoredFormat(sheetId, coord)?.displayFormat).toBeUndefined();
    expect([0, 1, 2, 3, 4, 5].map(row => before.cellEditorInput(sheetId, {row, col: 0}))).toEqual(locale === "fr-FR"
      ? ["45293", "1,50", "=45293", "'45293", "VRAI", "=1/0"]
      : ["45293", "1.50", "=45293", "'45293", "TRUE", "=1/0"]);
  } finally {r.dispose();}
});

it.each(["row", "column"] as const)("typed numeric editor inherits the %s date format", async axis => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "45293"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: axis === "column" ? {row: 1048575, col: 0} : {row: 0, col: 16383}}], format: {displayFormat: "m/d/yyyy"}});
    const before = r.snapshot(), sheet = before.document().sheets[sheetId];
    expect(sheet.cells).toHaveLength(1);
    expect(sheet.cells[0].data.format).toBeUndefined();
    expect(axis === "column" ? sheet.columnFormats : sheet.rowFormats).toEqual([{start: 0, end: 0, format: {displayFormat: "m/d/yyyy"}}]);
    expect(before.cellEditorInput(sheetId, coord)).toBe("1/2/2024");
  } finally {r.dispose();}
});

it("typed-write list validation keeps comparing source input under a later number format", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "0.00"}}]});
    await r.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range()], allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["1/2/2024"]}}}});
    expect((await r.execute({kind: "cells.edit", sheetId, ...coord, input: "1/2/2024"})).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, coord)?.value).toEqual({kind: "number", value: 45293});
    expect(r.snapshot().cellEditorInput(sheetId, coord)).toBe("45293");
    const before = r.snapshot();
    const rejected = await r.execute({kind: "cells.edit", sheetId, ...coord, input: "45293"});
    expect(rejected).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(rejected.validation).toHaveLength(1);
    expect(before.document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect(r.snapshot()).toBe(before);
  } finally {r.dispose();}
});

it("typed text-number Fill Series keeps its numeric seed after a date format", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "45293"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "m/d/yyyy"}}]});
    expect((await r.execute({kind: "range.fill", sheetId, range: range(2), options: {kind: "series", direction: "down", seriesType: "text-number", step: 1}})).status).toBe("committed");
    expect(r.snapshot().cells(sheetId, range(2)).map(c => c.cell.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45294}, {kind: "number", value: 45295}]);
  } finally {r.dispose();}
});

it("autofill steps numerically under a numeric format while retaining temporal seed provenance", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1/2/2024"}, {row: 1, col: 0, input: "1/3/2024"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "0.00"}}))});
    expect((await r.execute({kind: "range.autofill", sheetId, source: range(1), target: {row: 3, col: 0}})).status).toBe("committed");
    const cells = r.snapshot().cells(sheetId, range(3));
    expect(cells).toHaveLength(4);
    expect(cells.map(c => c.cell.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45294}, {kind: "number", value: 45295}, {kind: "number", value: 45296}]);
    expect(cells.map(c => c.cell.source)).toEqual([{kind: "temporal", temporalKind: "date"}, {kind: "temporal", temporalKind: "date"}, {kind: "temporal", temporalKind: "date"}, {kind: "temporal", temporalKind: "date"}]);
    expect(cells.map(c => r.snapshot().cellEditorInput(sheetId, c))).toEqual(["45293", "45294", "45295", "45296"]);
  } finally {r.dispose();}
});

it("numbers entered under Text remain text", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "@"}}]});
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "1.50"}]});
    expect(r.snapshot().cell(sheetId, coord)).toMatchObject({value: "1.50", source: {kind: "text"}});
    expect(r.snapshot().cellEditorInput(sheetId, coord)).toBe("1.50");
  } finally {r.dispose();}
});
