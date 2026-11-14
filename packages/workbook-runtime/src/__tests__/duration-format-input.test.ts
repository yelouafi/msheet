import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1", coord = {row: 0, col: 0};
// Existing formatTemporalInput spelling and epoch, as required by DUR-a.
const cases = [
  {input: "0.5", format: "[h]:mm:ss", en: "12:00:00 PM", fr: "12:00:00"},
  {input: "1.25", format: "[h]:mm:ss", en: "12/31/1899 6:00:00 AM", fr: "31/12/1899 6:00:00"},
  {input: "1.25", format: "[h]:mm", en: "12/31/1899 6:00:00 AM", fr: "31/12/1899 6:00:00"},
  {input: "0.0625", format: "[mm]:ss", en: "1:30:00 AM", fr: "1:30:00"},
  {input: "-0.25", format: "[h]:mm", en: "-0.25", fr: "-0,25"},
  {input: "0.008686342592592593", format: "mm:ss.0", en: "12:12:31 AM", fr: "0:12:31"},
] as const;
it.each(["en-US", "fr-FR"])("elapsed editor and Find Formulas use temporal text with negative numeric fallback in %s", async locale => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: cases.map(({input}, row) => ({row, col: 0, input}))});
    await r.execute({kind: "cells.format", sheetId, writes: cases.map(({format}, row) => ({row, col: 0, format: {displayFormat: format}}))});
    await r.execute({kind: "workbook.setSettings", settings: {locale}});
    const snapshot = r.snapshot();
    expect(snapshot.cells(sheetId, {start: coord, end: {row: 5, col: 0}})).toHaveLength(6);
    expect(cases.map((_, row) => snapshot.cellEditorInput(sheetId, {row, col: 0})))
      .toEqual(cases.map(c => locale === "en-US" ? c.en : c.fr));
    expect(snapshot.findCells({query: locale === "en-US" ? "12:00:00 PM" : "12:00:00", lookIn: "formulas", matchEntireCell: true}).map(m => m.address)).toEqual(["A1"]);
    expect(snapshot.findCells({query: "0.5", lookIn: "formulas", matchEntireCell: true})).toEqual([]);
    expect(snapshot.cell(sheetId, {row: 4, col: 0})).toMatchObject({value: {kind: "number", value: -0.25}, format: {displayFormat: "[h]:mm"}});
    expect(r.snapshot()).toBe(snapshot);
  } finally {r.dispose();}
});
it("bare elapsed hours use the existing time editor spelling", async () => {
  const r = createWorkbookRuntime({settings: {locale: "en-US"}}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "0.5"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "[h]"}}]});
    const snapshot = r.snapshot();
    expect(snapshot.cells(sheetId, {start: coord, end: coord})).toHaveLength(1);
    expect(snapshot.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value: 0.5}, format: {displayFormat: "[h]"}});
    expect(snapshot.cellEditorInput(sheetId, coord)).toBe("12:00:00 PM");
  } finally {r.dispose();}
});
it("mixed clock and elapsed autofill lanes form an exact numeric series", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "0.25"}, {row: 1, col: 0, input: "0.5"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "h:mm"}}, {row: 1, col: 0, format: {displayFormat: "[h]:mm:ss"}}]});
    expect((await r.execute({kind: "range.autofill", sheetId, source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}})).status).toBe("committed");
    const snapshot = r.snapshot(), cells = snapshot.cells(sheetId, {start: coord, end: {row: 3, col: 0}});
    expect(cells).toHaveLength(4);
    expect(cells.map(c => c.cell.value)).toEqual([{kind: "number", value: 0.25}, {kind: "number", value: 0.5}, {kind: "number", value: 0.75}, {kind: "number", value: 1}]);
    expect(cells.map(c => snapshot.format(sheetId, c).format?.displayFormat)).toEqual(["h:mm", "[h]:mm:ss", "h:mm", "[h]:mm:ss"]);
  } finally {r.dispose();}
});

it.each(["[h]:mm:ss", "[h]:mm"])("editing elapsed date-time text follows the DUR-b format matrix for %s", async displayFormat => {
  const r = createWorkbookRuntime({settings: {locale: "en-US"}}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "1.25"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat}}]});
    expect(r.snapshot().cellEditorInput(sheetId, coord)).toBe("12/31/1899 6:00:00 AM");
    expect((await r.execute({kind: "cells.edit", sheetId, ...coord, input: "12/31/1899 7:30:00 AM"})).status).toBe("committed");
    const snapshot = r.snapshot();
    expect(snapshot.cells(sheetId, {start: coord, end: coord})).toHaveLength(1);
    expect(snapshot.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value: 1.3125}, source: {kind: "temporal", temporalKind: "date-time"},
      format: {displayFormat: displayFormat === "[h]:mm:ss" ? "m/d/yy h:mm" : "[h]:mm"}});
    expect(snapshot.cellEditorInput(sheetId, coord)).toBe("12/31/1899 7:30:00 AM");
  } finally {r.dispose();}
});

it("source-less elapsed list validation compares temporal editor text", async () => {
  const r = createWorkbookRuntime({settings: {locale: "en-US"}}, error => {throw error;});
  const destination = {start: {row: 0, col: 2}, end: {row: 0, col: 2}};
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "0.5"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {displayFormat: "[h]:mm:ss"}}]});
    await r.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [destination], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "literal", values: ["12:00:00 PM"]}}}});
    expect((await r.execute({kind: "range.pasteSpecial", sources: [r.snapshot().captureRange(sheetId, {start: coord, end: coord})],
      targetSheetId: sheetId, targetRange: destination, options: {mode: "values", operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    const snapshot = r.snapshot();
    expect(snapshot.cells(sheetId, destination)).toHaveLength(1);
    expect(snapshot.cell(sheetId, {row: 0, col: 2})).toMatchObject({value: {kind: "number", value: 0.5}, format: {displayFormat: "[h]:mm:ss"}});
    expect(snapshot.cell(sheetId, {row: 0, col: 2})?.source).toBeUndefined();
    expect(snapshot.cellEditorInput(sheetId, {row: 0, col: 2})).toBe("12:00:00 PM");
  } finally {r.dispose();}
});
