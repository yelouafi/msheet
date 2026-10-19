import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookSession, loadWorkbookSession } from "../runtime";
import { getWorkbookHyperlinkDestination } from "../workbook-hyperlink";
it("keeps imported formula-like text inert while entered LET hyperlinks recalculate, fill and restore", async () => {
  const options = { rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS }, session = createWorkbookSession(options, error => { throw error; });
  const literal = '=HYPERLINK("https://example.test/literal","Same")', formula = '=LET(x,HYPERLINK(B1,"Same"),x)';
  try {
    expect((await session.importRows('Combined', [[literal, 'https://example.test/one', formula], ['00123', 'https://example.test/two', 'TRUE']], { columnTypes: ['text', 'automatic', 'text'] })).status).toBe('committed');
    const sheetId = session.snapshot().activeSheetId, select = (row: number, col: number) => session.select(sheetId, { activeCell: { row, col }, ranges: [{ start: { row, col }, end: { row, col } }] });
    const cell = (row: number, col: number) => session.snapshot().workbook.cell(sheetId, { row, col });
    const destination = (row: number, col: number) => getWorkbookHyperlinkDestination(session.snapshot(), { sheetId, cell: { row, col } });
    expect(cell(0, 0)).toMatchObject({ input: "'" + literal, value: literal, source: { kind: 'text' } });
    expect(cell(0, 2)).toMatchObject({ value: formula, source: { kind: 'text' } });
    expect(destination(0, 0)).toEqual({ ok: false, code: 'noHyperlink' });
    expect((await session.execute({ kind: 'range.copy', sourceSheetId: sheetId, sourceRange: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, targetSheetId: sheetId, targetStart: { row: 3, col: 0 } })).status).toBe('committed');
    expect(cell(3, 0)).toMatchObject({ input: "'" + literal, value: literal, source: { kind: 'text' } });
    expect(destination(3, 0)).toEqual({ ok: false, code: 'noHyperlink' });
    const imported = session.snapshot().workbook.document();
    select(0, 0);
    session.beginEdit();
    expect(session.snapshot().editing?.input).toBe("'" + literal);
    await session.commitEdit();
    expect(session.snapshot().workbook.document()).toEqual(imported);
    select(0, 3);
    session.beginEdit('=HYPERLINK(B1,"Same")');
    expect((await session.commitEdit())?.status).toBe('committed');
    select(0, 4);
    session.beginEdit(formula);
    expect((await session.commitEdit())?.status).toBe('committed');
    expect(destination(0, 3)).toMatchObject({ ok: true, kind: 'external', url: 'https://example.test/one' });
    expect(destination(0, 4)).toMatchObject({ ok: true, kind: 'external', url: 'https://example.test/one' });
    expect((await session.execute({ kind: 'range.fill', sheetId, range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } }, options: { kind: 'copy', direction: 'down' } })).status).toBe('committed');
    expect(cell(1, 4)).toMatchObject({ input: '=LET(x,HYPERLINK(B2,"Same"),x)', value: 'Same', formulaHyperlinkTarget: 'https://example.test/two' });
    const before = session.snapshot().workbook.document();
    expect((await session.execute({ kind: 'cells.write', sheetId, writes: [{ row: 0, col: 1, input: 'https://example.test/new' }] })).status).toBe('committed');
    const after = session.snapshot().workbook.document();
    expect(destination(0, 4)).toMatchObject({ url: 'https://example.test/new' });
    expect(cell(0, 4)?.value).toBe('Same');
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(destination(0, 4)).toMatchObject({ url: 'https://example.test/one' });
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(destination(0, 4)).toMatchObject({ url: 'https://example.test/new' });
    const restored = loadWorkbookSession(after, options, error => { throw error; });
    expect(restored.status).toBe('loaded');
    if (restored.status !== 'loaded')
      throw Error(restored.message);
    try {
      expect(restored.session.snapshot().workbook.document()).toEqual(after);
      expect(getWorkbookHyperlinkDestination(restored.session.snapshot(), { sheetId, cell: { row: 0, col: 0 } })).toEqual({ ok: false, code: 'noHyperlink' });
      expect(getWorkbookHyperlinkDestination(restored.session.snapshot(), { sheetId, cell: { row: 0, col: 4 } })).toMatchObject({ url: 'https://example.test/new' });
    }
    finally {
      restored.session.dispose();
    }
  }
  finally {
    session.dispose();
  }
});
it("keeps Text columns inert with formula opt-in enabled while Automatic HYPERLINK evaluates", async () => {
  const session = createWorkbookSession({ formulaFunctionPacks: FORMULA_FUNCTION_PACKS }, error => { throw error; });
  const literal = '=HYPERLINK("https://example.test/current","Same")', bound = '=LET(x,HYPERLINK("https://example.test/current","Same"),x)';
  try {
    expect((await session.importRows('Opt in', [[literal, literal, bound]], { columnTypes: ['text', 'automatic', 'text'], importFormulas: true })).status).toBe('committed');
    const snapshot = session.snapshot(), sheetId = snapshot.activeSheetId;
    for (const [col, value] of [[0, literal], [2, bound]] as const) {
      expect(snapshot.workbook.cell(sheetId, { row: 0, col })).toMatchObject({ value, source: { kind: 'text' } });
      expect(snapshot.workbook.cell(sheetId, { row: 0, col })?.formulaHyperlinkTarget).toBeUndefined();
      expect(getWorkbookHyperlinkDestination(snapshot, { sheetId, cell: { row: 0, col } })).toEqual({ ok: false, code: 'noHyperlink' });
    }
    expect(snapshot.workbook.cell(sheetId, { row: 0, col: 1 })).toMatchObject({ value: 'Same', source: { kind: 'formula' }, formulaHyperlinkTarget: 'https://example.test/current' });
  }
  finally {
    session.dispose();
  }
});
