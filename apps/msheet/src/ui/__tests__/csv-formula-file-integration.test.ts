import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookSession, loadWorkbookSession, getWorkbookHyperlinkDestination } from "@msheet/session/runtime";
import { RuntimeMsheetFormatAdapter } from "@msheet/msheet-format/runtime";
import { RuntimeWorkbookXlsxAdapter } from "@msheet/workbook-xlsx/runtime";
it("keeps CSV literals separate from entered and XLSX-imported LET hyperlink formulas through both adapters", async () => {
  const options = { formulaFunctionPacks: FORMULA_FUNCTION_PACKS }, session = createWorkbookSession({ ...options, rows: 20, cols: 10 }, error => { throw error; });
  const literal = '=HYPERLINK("https://example.test/literal","Same")', bound = '=LET(x,HYPERLINK(B1,"Same"),x)';
  try {
    expect((await session.importRows('Combined', [[literal, 'https://example.test/one', bound], ['00123', 'https://example.test/two', 'TRUE']])).status).toBe('committed');
    const id = session.snapshot().activeSheetId;
    expect((await session.execute({ kind: 'cells.write', sheetId: id, writes: [{ row: 0, col: 3, input: '=HYPERLINK(B1,"Same")' }, { row: 0, col: 4, input: bound }] })).status).toBe('committed');
    expect((await session.execute({ kind: 'range.copy', sourceSheetId: id, sourceRange: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, targetSheetId: id, targetStart: { row: 3, col: 0 } })).status).toBe('committed');
    for (const adapter of [new RuntimeMsheetFormatAdapter(options), new RuntimeWorkbookXlsxAdapter(options)]) {
      const saved = await adapter.export(session.snapshot().workbook.document()), opened = await adapter.import(saved.bytes);
      const loaded = loadWorkbookSession(opened.document, options, error => { throw error; });
      expect(loaded.status).toBe('loaded');
      if (loaded.status !== 'loaded')
        throw Error(loaded.message);
      try {
        const workbook = loaded.session.snapshot().workbook, sheetId = workbook.sheets.find(sheet => sheet.name === 'Combined')!.id;
        const destination = (row: number, col: number) => getWorkbookHyperlinkDestination(loaded.session.snapshot(), { sheetId, cell: { row, col } });
        for (const [row, col, value] of [[0, 0, literal], [0, 2, bound], [3, 0, literal]] as const) {
          expect(workbook.cell(sheetId, { row, col })).toMatchObject({ value, source: { kind: 'text' } });
          expect(destination(row, col)).toEqual({ ok: false, code: 'noHyperlink' });
        }
        expect(destination(0, 3)).toMatchObject({ ok: true, kind: 'external', url: 'https://example.test/one' });
        expect(destination(0, 4)).toMatchObject({ ok: true, kind: 'external', url: 'https://example.test/one' });
        loaded.session.select(sheetId, { activeCell: { row: 3, col: 0 }, ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }] });
        loaded.session.beginEdit();
        await loaded.session.commitEdit();
        expect(loaded.session.snapshot().workbook.cell(sheetId, { row: 3, col: 0 })).toMatchObject({ value: literal, source: { kind: "text" } });
        expect(destination(3, 0)).toEqual({ ok: false, code: "noHyperlink" });
        expect((await loaded.session.execute({ kind: 'cells.write', sheetId, writes: [{ row: 0, col: 1, input: 'https://example.test/updated' }] })).status).toBe('committed');
        expect(destination(0, 3)).toMatchObject({ url: 'https://example.test/updated' });
        expect(destination(0, 4)).toMatchObject({ url: 'https://example.test/updated' });
      }
      finally {
        loaded.session.dispose();
      }
    }
  }
  finally {
    session.dispose();
  }
});
