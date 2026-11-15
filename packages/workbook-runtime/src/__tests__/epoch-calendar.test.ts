import {expect, it} from 'vitest';
import {formatCellScalarValue} from '@msheet/formula/display-format';
import {createWorkbookRuntime} from '../index';
const sheetId = 'sheet-1', coord = {row: 0, col: 0};
const range = (last: number) => ({start: coord, end: {row: last, col: 0}});

const entry = [
  ['1/1/1900', 1, 'm/d/yy'], ['1/2/1900', 2, 'm/d/yy'], ['2/28/1900', 59, 'm/d/yy'],
  ['2/29/1900', 60, 'm/d/yy'], ['3/1/1900', 61, 'm/d/yy'],
  ['1/1/1900 6:00', 1.25, 'm/d/yy h:mm'], ['2/29/1900 12:00', 60.5, 'm/d/yy h:mm'],
  ['Jan 1, 1900', 1, 'd-mmm-yy'], ['29-Feb-1900', 60, 'd-mmm-yy'], ['1900-02-29', 60, 'm/d/yy'],
  ['Feb 1900', 32, 'mmm-yy'], ['12/31/1899', 0, 'm/d/yy'], ['12/30/1899', -1, 'm/d/yy'],
  ['1/1/1899', -364, 'm/d/yy'], ['1-Jan-00', 36526, 'd-mmm-yy'], ['2/29/00', 36585, 'm/d/yy'],
] as const;
it('publishes the Excel typed-entry table with inferred formats and temporal kinds', async () => {
  const r = createWorkbookRuntime({settings: {locale: 'en-US'}}, e => {throw e;});
  try {
    expect((await r.execute({kind: 'cells.write', sheetId, writes: entry.map(([input], row) => ({row, col: 0, input}))})).status).toBe('committed');
    const cells = r.snapshot().cells(sheetId, range(15));
    expect(cells).toHaveLength(16);
    expect(cells.map(({cell}) => [cell.value, cell.format?.displayFormat, cell.source])).toEqual(entry.map(([input, value, format]) => [
      {kind: 'number', value}, format, {kind: 'temporal', temporalKind: input.includes('6:00') || input.includes('12:00') ? 'date-time' : 'date'},
    ]));
    const invalid = ['1/0/1900', '0/1/1900', 'Jan 0, 1900', '2/29/1901', '2/30/1900'];
    await r.execute({kind: 'cells.write', sheetId, writes: invalid.map((input, row) => ({row, col: 1, input}))});
    const text = r.snapshot().cells(sheetId, {start: {row: 0, col: 1}, end: {row: 4, col: 1}});
    expect(text).toHaveLength(5);
    expect(text.map(({cell}) => [cell.value, cell.source, cell.format])).toEqual(invalid.map(value => [value, {kind: 'text'}, undefined]));
  } finally {r.dispose();}
});

it.each(['en-US', 'fr-FR'])('editor, Find Formulas and unchanged recommit round-trip early dates in %s', async locale => {
  const r = createWorkbookRuntime({settings: {locale, dateOrderPreference: 'mdy'}}, e => {throw e;});
  const values = [1, 60, 0, 0.25, 1.25, 60.75, -1];
  const formats = ['m/d/yyyy', 'm/d/yyyy', 'm/d/yyyy', 'm/d/yy h:mm', '[h]:mm:ss', 'm/d/yy h:mm', 'm/d/yyyy'];
  const dates = ['1/1/1900', '2/29/1900', '12/31/1899', '12/31/1899', '1/1/1900', '2/29/1900', '-1'];
  const texts = dates.map((date, row) => row === 3 || row === 4 ? `${date} 6:00:00${locale === 'en-US' ? ' AM' : ''}`
    : row === 5 ? `${date} ${locale === 'en-US' ? '6:00:00 PM' : '18:00:00'}` : date);
  try {
    await r.execute({kind: 'cells.write', sheetId, writes: values.map((value, row) => ({row, col: 0, input: String(value).replace('.', locale === 'fr-FR' ? ',' : '.')}))});
    await r.execute({kind: 'cells.format', sheetId, writes: formats.map((displayFormat, row) => ({row, col: 0, format: {displayFormat}}))});
    const before = r.snapshot();
    expect(before.cells(sheetId, range(6))).toHaveLength(7);
    expect(values.map((_, row) => before.cellEditorInput(sheetId, {row, col: 0}))).toEqual(texts);
    expect(before.findCells({query: '2/29/1900', lookIn: 'formulas', matchEntireCell: true}).map(m => m.address)).toEqual(['A2']);
    for (let row = 0; row < values.length; row++) {
      await r.execute({kind: 'cells.edit', sheetId, row, col: 0, input: texts[row]});
      expect(r.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual({kind: 'number', value: values[row]});
      expect(r.snapshot().format(sheetId, {row, col: 0}).format?.displayFormat).toBe(formats[row]);
    }
    expect(before.cells(sheetId, range(6)).map(c => c.cell.value)).toEqual(values.map(value => ({kind: 'number', value})));
  } finally {r.dispose();}
});
it('edited leap-day recommit publishes the same serial and restores exact undo/redo state', async () => {
  const r = createWorkbookRuntime({settings: {locale: 'en-US'}}, e => {throw e;});
  try {
    await r.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: '2/29/1900'}]});
    const before = r.snapshot();
    const result = await r.execute({kind: 'cells.edit', sheetId, ...coord, input: '2/29/1900 6:00'});
    expect(result.status).toBe('committed'); if (result.status !== 'committed') throw Error(result.status);
    const after = r.snapshot();
    expect(after.cells(sheetId, range(0))).toHaveLength(1);
    expect(after.cell(sheetId, coord)).toMatchObject({value: {kind: 'number', value: 60.25}, source: {kind: 'temporal', temporalKind: 'date-time'}, format: {displayFormat: 'm/d/yy'}});
    expect(after.cellEditorInput(sheetId, coord)).toBe('2/29/1900 6:00:00 AM');
    await r.restore(result.commit.history, 'undo'); expect(r.snapshot().document()).toEqual(before.document());
    await r.restore(result.commit.history, 'redo'); expect(r.snapshot().document()).toEqual(after.document());
  } finally {r.dispose();}
});
it('editing a one-day elapsed serial uses the Excel January date', async () => {
  const r = createWorkbookRuntime({settings: {locale: 'en-US'}}, e => {throw e;});
  try {
    await r.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: '1.25'}]});
    await r.execute({kind: 'cells.format', sheetId, writes: [{...coord, format: {displayFormat: '[h]:mm'}}]});
    await r.execute({kind: 'cells.edit', sheetId, ...coord, input: '1/1/1900 7:00'});
    expect(r.snapshot().cells(sheetId, range(0))).toHaveLength(1);
    expect(r.snapshot().cell(sheetId, coord)).toMatchObject({value: {kind: 'number', value: 1.2916666666666667}, source: {kind: 'temporal', temporalKind: 'date-time'}, format: {displayFormat: '[h]:mm'}});
  } finally {r.dispose();}
});

it.each([
  [57, 'date', 1, [57, 58, 59, 60, 61, 62]],
  [3, 'date', -1, [3, 2, 1, 0, -1, -2]],
  [5, 'weekday', 1, [5, 6, 9, 10, 11, 12, 13, 16]],
  [31, 'month', 1, [31, 60, 91, 121, 152, 182]],
  [29, 'month', 1, [29, 60, 89, 120, 150]],
  [60, 'month', 1, [60, 91, 121, 152, 182, 213, 244, 274]],
  [2, 'month', 12, [2, 368, 733]],
  [60, 'month', 12, [60, 425, 790, 1155, 1521]],
] as const)('fill publishes Excel series from %s by %s', async (start, seriesType, step, expected) => {
  const r = createWorkbookRuntime({settings: {locale: 'en-US'}}, e => {throw e;});
  try {
    const inputs: Record<number, string> = {57: '2/26/1900', 3: '1/3/1900', 5: '1/5/1900', 31: '1/31/1900', 29: '1/29/1900', 60: '2/29/1900', 2: '1/2/1900'};
    await r.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: inputs[start]}]});
    await r.execute({kind: 'cells.format', sheetId, writes: [{...coord, format: {displayFormat: 'm/d/yyyy'}}]});
    expect((await r.execute({kind: 'range.fill', sheetId, range: range(expected.length - 1), options: {kind: 'series', direction: 'down', seriesType, step}})).status).toBe('committed');
    const cells = r.snapshot().cells(sheetId, range(expected.length - 1));
    expect(cells).toHaveLength(expected.length);
    expect(cells.map(c => c.cell.value)).toEqual(expected.map(value => ({kind: 'number', value})));
    expect(cells.slice(1).map(c => [c.cell.source, c.cell.format])).toEqual(expected.slice(1).map(() => [{kind: 'temporal', temporalKind: 'date'}, {displayFormat: 'm/d/yyyy'}]));
    if (start === 60 && step === 12) expect(cells.map(c => formatCellScalarValue(c.cell.value, c.cell.format, 'en-US')))
      .toEqual(['2/29/1900', '2/28/1901', '2/28/1902', '2/28/1903', '2/29/1904']);
    if (start === 3) expect(cells.map(c => c.cell.input)).toEqual(['1/3/1900', '1/2/1900', '1/1/1900', '12/31/1899', '12/30/1899', '12/29/1899']);
  } finally {r.dispose();}
});
it('inferred descending autofill crosses day zero and retains continuous negative days', async () => {
  const r = createWorkbookRuntime({settings: {locale: 'en-US'}}, e => {throw e;});
  try {
    await r.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: '1/3/1900'}, {row: 1, col: 0, input: '1/2/1900'}]});
    await r.execute({kind: 'range.autofill', sheetId, source: range(1), target: {row: 5, col: 0}});
    const cells = r.snapshot().cells(sheetId, range(5));
    expect(cells).toHaveLength(6);
    expect(cells.map(c => c.cell.value)).toEqual([3, 2, 1, 0, -1, -2].map(value => ({kind: 'number', value})));
    expect(cells.map(c => c.cell.source)).toEqual(Array.from({length: 6}, () => ({kind: 'temporal', temporalKind: 'date'})));
  } finally {r.dispose();}
});

// Excel probe 2026-11-15: continue the explicit month series from the second seed.
it.each([
  [['3/31/1900', '2/29/1900'], -1, [91, 60, 31, 0, -31],
    ['3/31/1900', '2/29/1900', '1/31/1900', '1/0/1900', '11/30/1899']],
  [['2/29/1900', '3/31/1900'], 1, [60, 91, 121, 152, 182],
    ['2/29/1900', '3/31/1900', '4/30/1900', '5/31/1900', '6/30/1900']],
] as const)('publishes two-seed month fill %s with step %s', async (inputs, step, expected, displays) => {
  const r = createWorkbookRuntime({settings: {locale: 'en-US'}}, e => {throw e;});
  try {
    await r.execute({kind: 'cells.write', sheetId, writes: inputs.map((input, row) => ({row, col: 0, input}))});
    await r.execute({kind: 'cells.format', sheetId, writes: inputs.map((_, row) => ({row, col: 0, format: {displayFormat: 'm/d/yyyy'}}))});
    expect((await r.execute({kind: 'range.fill', sheetId,
      range: {start: {row: 1, col: 0}, end: {row: 4, col: 0}},
      options: {kind: 'series', direction: 'down', seriesType: 'month', step}})).status).toBe('committed');
    const cells = r.snapshot().cells(sheetId, range(4));
    expect(cells).toHaveLength(5);
    expect(cells.map(c => c.cell.value)).toEqual(expected.map(value => ({kind: 'number', value})));
    expect(cells.map(c => c.cell.source)).toEqual(Array.from({length: 5}, () => ({kind: 'temporal', temporalKind: 'date'})));
    expect(cells.map(c => c.cell.format)).toEqual(Array.from({length: 5}, () => ({displayFormat: 'm/d/yyyy'})));
    expect(cells.map(c => formatCellScalarValue(c.cell.value, c.cell.format, 'en-US'))).toEqual(displays);
  } finally {r.dispose();}
});
