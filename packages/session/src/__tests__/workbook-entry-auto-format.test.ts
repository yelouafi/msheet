import {expect, it} from 'vitest';
import {createWorkbookSession} from '../workbook-session';
import {getWorkbookCellReadModel} from '../workbook-cell-read-model';
import {getWorkbookTextToColumnsReadModel} from '../workbook-text-to-columns';
import {parseDelimitedText} from '@msheet/core/delimited-text';

it.each(['en-US', 'fr-FR'])('plain paste, Text to Columns and CSV Automatic infer date formats in %s', async locale => {
  const session = createWorkbookSession({settings: {locale}}, error => {throw error;});
  const sheetId = 'sheet-1', dateInput = locale === 'en-US' ? '1/2/2024' : '2/1/2024';
  try {
    expect((await session.pasteText(dateInput)).status).toBe('committed');
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toMatchObject({value: {kind: 'number', value: 45293}, format: {displayFormat: 'm/d/yy'}});
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 0}).display.text).toBe(locale === 'en-US' ? '1/2/2024' : '02/01/2024');
    expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(1);
    await session.execute({kind: 'cells.write', sheetId, writes: [{row: 1, col: 0, input: `${dateInput},13:30`}]});
    session.goTo('A2');
    const model = getWorkbookTextToColumnsReadModel(session.snapshot());
    expect(model.preview.rows).toEqual([[dateInput, '13:30']]);
    expect((await session.execute(model.command!)).status).toBe('committed');
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toMatchObject({value: {kind: 'number', value: 45293}, format: {displayFormat: 'm/d/yy'}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})).toMatchObject({value: {kind: 'number', value: 0.5625}, format: {displayFormat: 'h:mm'}});
    expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(3);
    expect((await session.importRows('Generated CSV', parseDelimitedText(`${dateInput},13:30`, {delimiter: ','}), {columnTypes: ['automatic', 'automatic']})).status).toBe('committed');
    const snapshot = session.snapshot(), importedId = snapshot.activeSheetId;
    expect(snapshot.workbook.cell(importedId, {row: 0, col: 0})).toMatchObject({value: {kind: 'number', value: 45293}, format: {displayFormat: 'm/d/yy'}});
    expect(snapshot.workbook.cell(importedId, {row: 0, col: 1})).toMatchObject({value: {kind: 'number', value: 0.5625}, format: {displayFormat: 'h:mm'}});
    expect(snapshot.workbook.document().sheets[importedId].cells).toHaveLength(2);
  } finally {session.dispose();}
});

it.each([['M/D/YY', 'toolbar.displayFormat.date'], ['M/D/YY H:MM', 'toolbar.displayFormat.dateTime'], ['m/d/yyyy', 'toolbar.displayFormat.custom']] as const)('labels regional %s in the number format menu', async (code, label) => {
  const {getDisplayFormatUiLabel} = await import('../display-format-menu');
  expect(getDisplayFormatUiLabel(code, '$', 'en-US', 'browser', key => key)).toBe(label);
});


it.each(['paste', 'F2'] as const)('%s of unchanged editor text uses its own number-format policy', async entry => {
  const session = createWorkbookSession({settings: {locale: 'en-US'}}, error => {throw error;});
  const sheetId = 'sheet-1', coord = {row: 0, col: 0};
  try {
    await session.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: '1.5'}]});
    await session.formatSelection({displayFormat: 'h:mm'});
    const before = session.snapshot();
    const editorText = before.workbook.cellEditorInput(sheetId, coord);
    expect(editorText).toBe('12/31/1899 12:00:00 PM');
    if (entry === 'paste') expect((await session.pasteText(editorText)).status).toBe('committed');
    else {
      session.beginEdit();
      expect(session.snapshot().editing?.input).toBe('12/31/1899 12:00:00 PM');
      expect(await session.commitEdit()).toMatchObject({status: 'committed'});
    }
    const after = session.snapshot();
    expect(after.editing).toBeNull();
    expect(after.workbook.document().sheets[sheetId].cells).toHaveLength(1);
    expect(after.workbook.cell(sheetId, coord)).toMatchObject({value: {kind: 'number', value: 1.5},
      format: {displayFormat: entry === 'paste' ? 'm/d/yy h:mm' : 'h:mm'}});
    expect(getWorkbookCellReadModel(after, coord).display.text).toBe(entry === 'paste' ? '12/31/1899 12:00' : '12:00');
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
