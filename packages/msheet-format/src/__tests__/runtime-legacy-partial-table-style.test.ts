import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS} from "@msheet/core/tables";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
const adapter = new RuntimeMsheetFormatAdapter({});
it.each([0, 1])("migrates partial boolean table styles in native version %s without coercing invalid flags", async version => {
  const engine = new SpreadsheetEngine({rows: 10, cols: 10, persistence: null});
  const sheetId = engine.getState().sheetOrder[0]!;
  engine.setCellInput(sheetId, 0, 0, "Product"); engine.setCellInput(sheetId, 1, 0, "Tea");
  const table = engine.createTableFromRange(sheetId, {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}})!;
  const document = JSON.parse(JSON.stringify(engine.createWorkbookDocument()));
  document.tables[table.id].style = {bandedRows: false, showFilterButtons: true};
  document.tables[table.id].showTotals = false;
  const bytes = (input: unknown) => new TextEncoder().encode(JSON.stringify({format: "msheet", version,
    [version === 0 ? "workbook" : "document"]: input}));
  const imported = await adapter.import(bytes(document));
  expect(imported.document.tables[table.id].style).toEqual({...DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS,
    bandedRows: false, showFilterButtons: true});
  expect(imported.document.tables[table.id].showTotals).toBe(false);
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
  for (const style of [{bandedRows: "false"}, {bandedRows: null}, {bandedRows: 0}, {unknown: true}, false, []]) {
    const malformed = structuredClone(document); malformed.tables[table.id].style = style;
    await expect(adapter.import(bytes(malformed))).rejects.toMatchObject({code: "invalid-document"});
  }
});
