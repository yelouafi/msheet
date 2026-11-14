import {expect, it} from 'vitest';
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from '@msheet/workbook-runtime';
import {formatCellDisplay} from '@msheet/formula/display-format';

const sheetId = 'sheet-1';
it('entry uses authored axes, stamps replacements, excludes CF and restores exact history', async () => {
  const seed = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document()));
  seed.dispose();
  document.sheets[sheetId].columnFormats = [
    {start: 0, end: 0, format: {displayFormat: 'h:mm'}},
    {start: 1, end: 1, format: {displayFormat: '0.00'}},
  ];
  document.sheets[sheetId].rowFormats = [{start: 1, end: 1, format: {displayFormat: 'h:mm'}}];
  // A cell record can mask the axis without owning its number format.
  document.sheets[sheetId].cells = [{row: 2, col: 1, data: {content: {kind: 'literal', input: '', value: null}, format: {bold: true}}}];
  const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect((await runtime.execute({kind: 'conditionalFormat.create', sheetId, definition: {
      ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}], condition: {type: 'formula', formula: '=1=1'}, format: {displayFormat: '0.00%'}},
    })).status).toBe('committed');
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {row: 0, col: 0, input: '1/2/2024'}, {row: 0, col: 1, input: '1/2/2024'},
      {row: 0, col: 2, input: '50%'}, {row: 1, col: 3, input: '1/2/2024'}, {row: 2, col: 1, input: '1/2/2024'},
    ]});
    expect(result.status).toBe('committed'); if (result.status !== 'committed') throw Error(result.status);
    const after = runtime.snapshot();
    expect(after.cell(sheetId, {row: 0, col: 0})?.format).toEqual({displayFormat: 'm/d/yy'});
    expect(after.cell(sheetId, {row: 0, col: 1})?.format).toBeUndefined();
    expect(after.authoredFormat(sheetId, {row: 0, col: 1})).toEqual({displayFormat: '0.00'});
    expect(after.cell(sheetId, {row: 0, col: 2})?.format).toEqual({displayFormat: '0%'});
    expect(after.format(sheetId, {row: 0, col: 2}).format?.displayFormat).toBe('0.00%');
    expect(after.cell(sheetId, {row: 1, col: 3})?.format).toEqual({displayFormat: 'm/d/yy'});
    expect(after.cell(sheetId, {row: 2, col: 1})?.format).toEqual({bold: true, displayFormat: 'm/d/yy'});
    expect(after.document().sheets[sheetId].cells).toHaveLength(5);
    expect(after.document().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect((await runtime.restore(result.commit.history, 'undo')).status).toBe('committed');
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 0, col: 0})).toEqual({displayFormat: 'h:mm'});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    expect((await runtime.restore(result.commit.history, 'redo')).status).toBe('committed');
    expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});

it('publishes sticky date and percent formats through number, text, formula edits and undo', async () => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    await runtime.execute({kind: 'cells.write', sheetId, writes: [{row: 0, col: 0, input: '1/2/2024'}, {row: 0, col: 1, input: '50%'}]});
    for (const [input, value, display] of [['5', {kind: 'number', value: 5}, '1/4/1900'], ['abc', 'abc', 'abc'], ['=1+1', {kind: 'number', value: 2}, '1/1/1900']] as const) {
      const before = runtime.snapshot();
      const result = await runtime.execute({kind: 'cells.write', sheetId, writes: [{row: 0, col: 0, input}, {row: 0, col: 1, input: '5'}]});
      expect(result.status).toBe('committed'); if (result.status !== 'committed') throw Error(result.status);
      const after = runtime.snapshot(), date = after.cell(sheetId, {row: 0, col: 0})!;
      expect(date.value).toEqual(value); expect(date.format).toEqual({displayFormat: 'm/d/yy'});
      expect(formatCellDisplay({input: date.input, value: date.value, format: date.format, source: date.source}, 'en-US').text).toBe(display);
      expect(after.cell(sheetId, {row: 0, col: 1})).toMatchObject({value: {kind: 'number', value: 5}, format: {displayFormat: '0%'}});
      expect(after.document().sheets[sheetId].cells).toHaveLength(2);
      await runtime.restore(result.commit.history, 'undo'); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, 'redo'); expect(runtime.snapshot().document()).toEqual(after.document());
    }
  } finally {runtime.dispose();}
});


it.each(['en-US', 'fr-FR'].flatMap(locale => [false, true].map(table => ({locale, table}))))('bulk entry infers formats even for text matching the editor in $locale (table growth: $table)', async ({locale, table}) => {
  const runtime = createWorkbookRuntime({settings: {locale, dateOrderPreference: 'mdy'}}, error => {throw error;});
  try {
    await runtime.execute({kind: 'cells.write', sheetId, writes: [{row: 0, col: 0, input: locale === 'en-US' ? '1.5' : '1,5'}, {row: 1, col: 0, input: locale === 'en-US' ? '1.5' : '1,5'}]});
    if (table) expect((await runtime.execute({kind: 'table.create', sheetId, start: {row: 0, col: 0}, end: {row: 0, col: 0}, hasHeaders: false})).status).toBe('committed');
    await runtime.execute({kind: 'cells.format', sheetId, writes: [{row: 0, col: 0, format: {displayFormat: 'h:mm'}}, {row: 1, col: 0, format: {displayFormat: 'mm:ss'}}]});
    const before = runtime.snapshot();
    expect(before.cellEditorInput(sheetId, {row: 0, col: 0})).toBe(locale === 'en-US' ? '12/31/1899 12:00:00 PM' : '12/31/1899 12:00:00');
    const result = await runtime.execute({kind: 'cells.editMany', sheetId, writes: [
      {row: 0, col: 0, input: before.cellEditorInput(sheetId, {row: 0, col: 0})},
      {row: 1, col: 0, input: '1/2/2024 13:30'},
    ]});
    expect(result.status).toBe('committed'); if (result.status !== 'committed') throw Error(result.status);
    const after = runtime.snapshot(), cells = after.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    expect(cells).toHaveLength(2);
    expect(cells.map(({cell}) => cell.value)).toEqual([{kind: 'number', value: 1.5}, {kind: 'number', value: 45293.5625}]);
    expect(cells.map(({cell}) => cell.format)).toEqual([{displayFormat: 'm/d/yy h:mm'}, {displayFormat: 'm/d/yy h:mm'}]);
    expect(cells.map(({cell}) => formatCellDisplay({input: cell.input, value: cell.value, format: cell.format, source: cell.source}, locale).text)).toEqual([locale === 'en-US' ? '12/31/1899 12:00' : '31/12/1899 12:00', locale === 'en-US' ? '1/2/2024 13:30' : '02/01/2024 13:30']);
    await runtime.restore(result.commit.history, 'undo'); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, 'redo'); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});


it('unchanged single-cell editor text keeps its base format through calculated table growth', async () => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {row: 0, col: 0, input: 'Time'}, {row: 1, col: 0, input: '2'}, {row: 2, col: 0, input: '1.5'},
    ]});
    expect((await runtime.execute({kind: 'table.create', sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.edit', sheetId, row: 1, col: 0, input: '=2'})).status).toBe('committed');
    await runtime.execute({kind: 'cells.format', sheetId, writes: [{row: 2, col: 0, format: {displayFormat: 'h:mm'}}]});
    const before = runtime.snapshot();
    expect(before.cellEditorInput(sheetId, {row: 2, col: 0})).toBe('12/31/1899 12:00:00 PM');
    expect(Object.values(before.tables)).toHaveLength(1);
    expect(before.tables['table-1'].range).toEqual({start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    const result = await runtime.execute({kind: 'cells.edit', sheetId, row: 2, col: 0, input: '12/31/1899 12:00:00 PM'});
    expect(result.status).toBe('committed'); if (result.status !== 'committed') throw Error(result.status);
    const after = runtime.snapshot();
    expect(after.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 2, col: 0}})).toHaveLength(3);
    expect(Object.values(after.tables)).toHaveLength(1);
    expect(after.tables['table-1'].range).toEqual({start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    const cell = after.cell(sheetId, {row: 2, col: 0})!;
    expect(cell).toMatchObject({value: {kind: 'number', value: 1.5}, format: {displayFormat: 'h:mm'}});
    expect(formatCellDisplay({input: cell.input, value: cell.value, format: cell.format, source: cell.source}, 'en-US').text).toBe('12:00');
    expect((await runtime.restore(result.commit.history, 'undo')).status).toBe('committed');
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, 'redo')).status).toBe('committed');
    expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
