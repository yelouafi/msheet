import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel} from "../workbook-cell-read-model";
import {getWorkbookFormulaBarReadModel} from "../workbook-formula-bar";
import {getWorkbookEditorReadModel} from "../workbook-editor-read-model";
import {getWorkbookTextToColumnsReadModel} from "../workbook-text-to-columns";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";

const sheetId = "sheet-1", coord = {row: 0, col: 0};
const range = {start: coord, end: coord};
const create = () => createWorkbookSession({}, error => {throw error;});
const display = (s: ReturnType<ReturnType<typeof create>["snapshot"]>) => {
  const {input, value, format, source} = s.workbook.cell(sheetId, coord)!;
  return formatCellDisplayValue({input, value, format, source}, s.workbook.settings.locale);
};

it.each(["en-US", "fr-FR"])("typed date Find and Replace follow formula bar and F2 in %s", async locale => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "45293"}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "m/d/yyyy"}}]});
    await s.execute({kind: "workbook.setSettings", settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}});
    const editor = locale === "fr-FR" ? "2/1/2024" : "1/2/2024";
    expect(getWorkbookFormulaBarReadModel(s.snapshot()).input).toBe(editor);
    s.beginEdit();
    expect(s.snapshot().editing?.input).toBe(editor);
    expect(getWorkbookEditorReadModel(s.snapshot())?.edit.input).toBe(editor);
    s.cancelEdit();
    const matches = s.snapshot().workbook.findCells({query: editor, lookIn: "formulas", matchEntireCell: true});
    expect(matches).toHaveLength(1);
    expect(matches[0]).toMatchObject({address: "A1", row: 0, col: 0});
    expect(s.snapshot().workbook.findCells({query: "45293", lookIn: "formulas", matchEntireCell: true})).toEqual([]);
    expect(await s.replaceAll({query: "2024", replacement: "2025", range})).toEqual({ok: true, replacementCount: 1});
    expect(s.snapshot().workbook.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value: 45659}, format: {displayFormat: "m/d/yyyy"}, source: {kind: "temporal", temporalKind: "date"}});
  } finally {s.dispose();}
});

it.each([
  {input: "1/2/2024", format: "0.00", editors: ["45293", "45293"], displays: ["45293.00", "45293,00"], value: 45293, oldSource: {kind: "temporal", temporalKind: "date"}, source: {kind: "number", fractionDigits: 0, isPercent: false}},
  {input: "45293", format: "m/d/yyyy", editors: ["1/2/2024", "2/1/2024"], displays: ["1/2/2024", "1/2/2024"], value: 45293, oldSource: {kind: "number", fractionDigits: 0, isPercent: false}, source: {kind: "temporal", temporalKind: "date"}},
  {input: "0.011", format: "0.0%", editors: ["1.1%", "1,1%"], displays: ["1.1%", "1,1%"], value: 0.011, oldSource: {kind: "number", fractionDigits: 3, isPercent: false}, source: {kind: "number", fractionDigits: 1, isPercent: true}},
].flatMap(c => ["en-US", "fr-FR"].map(locale => ({...c, locale,
  editor: c.editors[locale === "fr-FR" ? 1 : 0], displayText: c.displays[locale === "fr-FR" ? 1 : 0],
}))))("F2 Enter reparses $input under $format in $locale and undo redo restore exact versions", async ({input, format, editor, displayText, value, oldSource, source, locale}) => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...coord, input}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: format}}]});
    await s.execute({kind: "workbook.setSettings", settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}});
    const before = s.snapshot(), oldCell = before.workbook.cell(sheetId, coord)!;
    expect(oldCell.source).toEqual(oldSource);
    expect(display(before)).toBe(displayText);
    s.beginEdit(); expect(s.snapshot().editing?.input).toBe(editor);
    expect(await s.commitEdit()).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.editing).toBeNull();
    expect(after.workbook.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value}, source});
    expect(after.workbook.cell(sheetId, coord)?.source).not.toEqual(oldCell.source);
    expect(after.workbook.cell(sheetId, coord)?.format).toEqual(oldCell.format);
    expect(display(after)).toBe(displayText);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo();
    expect(s.snapshot().workbook.cell(sheetId, coord)).toEqual(oldCell);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth);
    await s.redo();
    expect(s.snapshot().workbook.cell(sheetId, coord)).toEqual(after.workbook.cell(sheetId, coord));
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(after.history.undoDepth);
  } finally {s.dispose();}
});

it.each(["en-US", "fr-FR"])("typed percent parsing stores exact decimal values in %s", async locale => {
  const s = createWorkbookSession({settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: ["56.7%", "0.7%"].map((input, row) => ({row, col: 0, input: locale === "fr-FR" ? input.replace(".", ",") : input}))});
    expect(s.snapshot().workbook.cells(sheetId, {start: coord, end: {row: 1, col: 0}}).map(c => c.cell.value)).toEqual([{kind: "number", value: 0.567}, {kind: "number", value: 0.007}]);
  } finally {s.dispose();}
});

it("typed Text to Columns keeps source text while formula bar uses the number format", async () => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "1/2/2024"}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "0.00"}}]});
    expect(getWorkbookFormulaBarReadModel(s.snapshot()).input).toBe("45293");
    const model = getWorkbookTextToColumnsReadModel(s.snapshot(), {delimiter: "/", destination: {sheetId, anchor: "C1"}});
    expect(model.preview).toEqual({rowCount: 1, columnCount: 3, rows: [["1", "2", "2024"]], rowsTruncated: false, columnsTruncated: false});
    expect((await s.execute(model.command!)).status).toBe("committed");
    expect(s.snapshot().workbook.cells(sheetId, {start: {row: 0, col: 2}, end: {row: 0, col: 4}}).map(c => c.cell.value)).toEqual([{kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "number", value: 2024}]);
  } finally {s.dispose();}
});

it.each(["en-US", "fr-FR"])("generated XLSX numeric sources retain whole seconds and expose 15-digit recommit in %s", async locale => {
  const fixture = create();
  try {
    await fixture.execute({kind: "cells.write", sheetId, writes: ["45293.125", "1.5", "0.30000000000000004", "0.123456789"].map((input, row) => ({row, col: 0, input}))});
    await fixture.execute({kind: "cells.format", sheetId, writes: ["m/d/yyyy", "h:mm", "0.00", "h:mm"].map((displayFormat, row) => ({row, col: 0, format: {displayFormat}}))});
    const exported = await serializeRuntimeXlsxWorkbook(fixture.snapshot().workbook.document());
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes);
    const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected load");
    const s = loaded.session;
    try {
      await s.execute({kind: "workbook.setSettings", settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}});
      const initial = s.snapshot();
      expect(initial.workbook.cells(sheetId, {start: coord, end: {row: 3, col: 0}}).map(c => c.cell.value)).toEqual([
        {kind: "number", value: 45293.125}, {kind: "number", value: 1.5},
        {kind: "number", value: 0.30000000000000004}, {kind: "number", value: 0.123456789},
      ]);
      expect(initial.workbook.cells(sheetId, {start: coord, end: {row: 3, col: 0}}).map(c => c.cell.source)).toEqual([
        {kind: "temporal", temporalKind: "date"}, {kind: "temporal", temporalKind: "time"},
        {kind: "number", fractionDigits: 15, isPercent: false}, {kind: "temporal", temporalKind: "time"},
      ]);
      const editors = locale === "fr-FR"
        ? ["2/1/2024 3:00:00", "31/12/1899 12:00:00", "0,3", "2:57:47"]
        : ["1/2/2024 3:00:00 AM", "12/31/1899 12:00:00 PM", "0.3", "2:57:47 AM"];
      expect([0, 1, 2, 3].map(row => initial.workbook.cellEditorInput(sheetId, {row, col: 0}))).toEqual(editors);
      for (const [row, value] of [[0, 45293.125], [1, 1.5], [2, 0.3], [3, 0.12346064814814815]]) {
        s.goTo(`A${row + 1}`);
        const before = s.snapshot();
        s.beginEdit(); expect(s.snapshot().editing?.input).toBe(editors[row]);
        expect(await s.commitEdit()).toMatchObject({status: "committed"});
        const after = s.snapshot();
        expect(after.workbook.cell(sheetId, {row, col: 0})?.value).toEqual({kind: "number", value});
        expect(after.workbook.cell(sheetId, {row, col: 0})?.format).toEqual(before.workbook.cell(sheetId, {row, col: 0})?.format);
        expect(getWorkbookCellReadModel(after, {row, col: 0}).display.text).toBe(getWorkbookCellReadModel(before, {row, col: 0}).display.text);
        expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
        await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
        await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      }
    } finally {s.dispose();}
  } finally {fixture.dispose();}
});

it.each(['en-US', 'fr-FR'])('F2 Enter keeps inferred percent precision and exact undo redo in %s', async locale => {
  const s = createWorkbookSession({settings: {locale, decimalSeparator: locale === 'fr-FR' ? ',' : '.'}}, error => {throw error;});
  try {
    expect((await s.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: locale === 'fr-FR' ? '1,50%' : '1.50%'}]})).status).toBe('committed');
    const before = s.snapshot();
    expect(before.workbook.cells(sheetId, range)).toHaveLength(1);
    expect(before.workbook.cell(sheetId, coord)?.format).toEqual({displayFormat: '0.00%'});
    expect(display(before)).toBe(locale === 'fr-FR' ? '1,50%' : '1.50%');
    s.beginEdit();
    expect(s.snapshot().editing?.input).toBe(locale === 'fr-FR' ? '1,5%' : '1.5%');
    expect(await s.commitEdit()).toMatchObject({status: 'committed'});
    const after = s.snapshot();
    expect(after.editing).toBeNull();
    expect(after.workbook.cell(sheetId, coord)).toMatchObject({value: {kind: 'number', value: 0.015},
      source: {kind: 'number', fractionDigits: 1, isPercent: true}, format: {displayFormat: '0.00%'}});
    expect(display(after)).toBe(locale === 'fr-FR' ? '1,50%' : '1.50%');
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo();
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth);
    await s.redo();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(after.history.undoDepth);
  } finally {s.dispose();}
});

// Owner policy: unchanged editor text reparses the value but keeps its display format.
it.each([
  {input: "1.5", value: 1.5, format: "h:mm", text: "12:00", en: "12/31/1899 12:00:00 PM", fr: "31/12/1899 12:00:00"},
  {input: "1.5", value: 1.5, format: "mm:ss", text: "00:00", en: "12/31/1899 12:00:00 PM", fr: "31/12/1899 12:00:00"},
  {input: "1.5", value: 1.5, format: "h:mm:ss", text: "12:00:00", en: "12/31/1899 12:00:00 PM", fr: "31/12/1899 12:00:00"},
  {input: "1.50", value: 1.5, format: "[h]:mm:ss", text: "36:00:00", en: "1.5", fr: "1,5"},
  {input: "0.125", value: 0.125, format: "d-mmm-yy", text: "30-Dec-99", en: "12/30/1899 3:00:00 AM", fr: "30/12/1899 3:00:00"},
].flatMap(row => ["en-US", "fr-FR"].map(locale => ({...row, locale}))))("unchanged F2 Enter preserves $input under $format in $locale with exact history", async ({input, value, format, text, en, fr, locale}) => {
  const s = create();
  try {
    expect((await s.execute({kind: "cells.write", sheetId, writes: [{...coord, input}]})).status).toBe("committed");
    expect((await s.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: format}}]})).status).toBe("committed");
    await s.execute({kind: "workbook.setSettings", settings: {locale, decimalSeparator: locale === "fr-FR" ? "," : "."}});
    const before = s.snapshot();
    expect(before.workbook.cells(sheetId, range)).toHaveLength(1);
    expect(display(before)).toBe(text);
    s.beginEdit();
    expect(s.snapshot().editing?.input).toBe(locale === "en-US" ? en : fr);
    expect(await s.commitEdit()).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.editing).toBeNull();
    expect(after.workbook.cells(sheetId, range)).toHaveLength(1);
    expect(after.workbook.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value}, format: {displayFormat: format}, source: format === "[h]:mm:ss" ? {kind: "number", fractionDigits: 1, isPercent: false} : {kind: "temporal", temporalKind: "date-time"}});
    expect(display(after)).toBe(text);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(after.history.undoDepth);
  } finally {s.dispose();}
});

it("new date-time text replaces a time-family format", async () => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "1.5"}]});
    await s.formatSelection({displayFormat: "h:mm"});
    s.beginEdit(); s.setEditInput("1/2/2024 13:30");
    expect(await s.commitEdit()).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.cells(sheetId, range)).toHaveLength(1);
    expect(after.workbook.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value: 45293.5625}, format: {displayFormat: "m/d/yy h:mm"}});
    expect(display(after)).toBe("1/2/2024 13:30");
  } finally {s.dispose();}
});

it.each(["en-US", "fr-FR"])("unchanged typed month-name date keeps d-mmm-yy in %s", async locale => {
  const s = createWorkbookSession({settings: {locale}}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "2-Jan-2024"}]});
    const before = s.snapshot();
    expect(before.workbook.cells(sheetId, range)).toHaveLength(1);
    expect(before.workbook.cell(sheetId, coord)?.format).toEqual({displayFormat: "d-mmm-yy"});
    s.beginEdit(); expect(s.snapshot().editing?.input).toBe(locale === "en-US" ? "1/2/2024" : "2/1/2024");
    expect(await s.commitEdit()).toMatchObject({status: "unchanged"});
    expect(s.snapshot().editing).toBeNull();
    expect(s.snapshot().workbook.cell(sheetId, coord)).toMatchObject({value: {kind: "number", value: 45293}, format: {displayFormat: "d-mmm-yy"}});
    expect(display(s.snapshot())).toBe("2-Jan-24");
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {s.dispose();}
});
