import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookTextToColumnsReadModel as read} from "../workbook-text-to-columns";
import {getWorkbookFormulaBarReadModel} from "../workbook-formula-bar";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {readXlsx} from "@msheet/xlsx";
const sheetId = "sheet-1", coord = {row: 0, col: 2};
const options = {mode: "values" as const, operation: "none" as const, skipBlanks: false, transpose: false};
const range = (row: number, col = 0) => ({start: {row, col}, end: {row, col}});
it.each([
  {input: "=45293", format: "m/d/yyyy", editor: "1/2/2024", value: 45293, spaceFields: ["1/2/2024"]},
  {input: "=45293.125", format: "m/d/yyyy", editor: "1/2/2024 3:00:00 AM", value: 45293.125, spaceFields: ["1/2/2024", "3:00:00", "AM"]},
  {input: "=1.25", format: "[h]:mm:ss", editor: "12/31/1899 6:00:00 AM", value: 1.25, spaceFields: ["12/31/1899", "6:00:00", "AM"]},
  {input: "=0.12345", format: "0%", editor: "12.345%", value: 0.12345, spaceFields: ["12.345%"]},
])("formula bar, edit, and Text to Columns share $editor", async ({input, format, editor, value, spaceFields}) => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: format}}]});
    await s.execute({kind: "range.pasteSpecial", sources: [s.snapshot().workbook.captureRange(sheetId, range(0))], targetSheetId: sheetId, targetRange: range(0, 2), options});
    s.goTo("C1");
    expect(getWorkbookFormulaBarReadModel(s.snapshot()).input).toBe(editor);
    s.beginEdit(); expect(s.snapshot().editing?.input).toBe(editor); s.cancelEdit();
    const model = read(s.snapshot());
    expect(model.preview).toMatchObject({rowCount: 1, columnCount: 1, rows: [[editor]]});
    expect(read(s.snapshot(), {delimiter: " "}).preview).toMatchObject({rowCount: 1, columnCount: spaceFields.length, rows: [spaceFields]});
    const before = s.snapshot();
    expect((await s.execute(model.command!)).status).toBe("committed");
    expect(s.snapshot().workbook.cell(sheetId, coord)?.value).toEqual({kind: "number", value});
    const after = s.snapshot();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("Values drops typed percent meaning in XLSX General; imported dates keep their source editor text", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "12%"}, {row: 1, col: 0, input: "1/2/2024"}]});
    s.goTo("A1"); s.copySelection(); s.goTo("C1");
    const before = s.snapshot();
    expect(await s.pasteSpecial(options)).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.cell(sheetId, coord)?.source).toBeUndefined();
    expect(after.workbook.cellEditorInput(sheetId, coord)).toBe("0.12");
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    const exported = await serializeRuntimeXlsxWorkbook(after.workbook.document());
    const xlsx = await readXlsx(exported.bytes);
    expect(xlsx.workbook.sheets).toHaveLength(1);
    const cell = xlsx.workbook.sheets[0].cells.find(c => c.row === 0 && c.col === 2)!;
    expect(cell.value).toEqual({kind: "number", value: 0.12});
    expect(xlsx.workbook.styles?.[cell.styleIndex ?? 0]?.numberFormat ?? "General").toBe("General");
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes);
    const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected load");
    try {
      expect(loaded.session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.source).toEqual({kind: "temporal", temporalKind: "date"});
      expect(loaded.session.snapshot().workbook.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("1/2/2024");
    } finally {loaded.session.dispose();}
  } finally {s.dispose();}
});
