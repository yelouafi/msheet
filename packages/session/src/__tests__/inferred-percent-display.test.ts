import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel} from "../workbook-cell-read-model";

it('retains typed percent decimals when a numeric value is pasted into the cell', async () => {
  const session = createWorkbookSession({rows: 2, cols: 2, settings: {locale: 'en-US'}}, () => {});
  try {
    session.beginEdit('12.5%');
    expect((await session.commitEdit())?.status).toBe('committed');
    const typed = session.snapshot().workbook.cell('sheet-1', {row: 0, col: 0});
    expect(typed).toMatchObject({value: {kind: 'number', value: 0.125},
      format: {displayFormat: '0.0%', displayFormatSource: 'auto'}});
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 0}).display).toEqual({text: '12.5%'});

    expect((await session.execute({kind: 'cells.write', sheetId: 'sheet-1',
      writes: [{row: 0, col: 1, input: '0.2'}]})).status).toBe('committed');
    session.goTo('B1');
    session.copySelection();
    session.goTo('A1');
    expect((await session.pasteSpecial({mode: 'values', operation: 'none', transpose: false, skipBlanks: false}))?.status)
      .toBe('committed');
    const pasted = session.snapshot().workbook.cell('sheet-1', {row: 0, col: 0});
    expect(pasted).toMatchObject({value: {kind: 'number', value: 0.2}, format: {displayFormat: '0.0%'}});
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 0}).display).toEqual({text: '20.0%'});
    expect(session.snapshot().workbook.cells('sheet-1', {start: {row: 0, col: 0}, end: {row: 0, col: 1}}))
      .toHaveLength(2);
  } finally {session.dispose();}
});
