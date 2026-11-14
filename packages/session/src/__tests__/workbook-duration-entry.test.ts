import {expect, it} from 'vitest';
import {createWorkbookSession} from '../workbook-session';
import {formatCellDisplay} from '@msheet/formula/display-format';

it('DUR-b session publishes typed duration display and current F2 spelling', async () => {
  const session = createWorkbookSession({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    expect((await session.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 0, col: 0, input: '30:00'}]})).status).toBe('committed');
    const workbook = session.snapshot().workbook, cell = workbook.cell('sheet-1', {row: 0, col: 0})!;
    expect(workbook.document().sheets['sheet-1'].cells).toHaveLength(1);
    expect(cell.value).toEqual({kind: 'number', value: 1.25});
    expect(cell.format).toEqual({displayFormat: '[h]:mm:ss'});
    expect(formatCellDisplay({input: cell.input, value: cell.value, format: cell.format}, 'en-US').text).toBe('30:00:00');
    // Elapsed editor inference is deliberately deferred to DUR-a.
    expect(workbook.cellEditorInput('sheet-1', {row: 0, col: 0})).toBe('1.25');
  } finally {session.dispose();}
});
