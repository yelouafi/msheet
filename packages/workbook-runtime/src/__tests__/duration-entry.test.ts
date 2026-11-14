import {expect, it} from 'vitest';
import {createWorkbookRuntime, loadWorkbookRuntime} from '../index';
import {createCellDataFromInput} from '@msheet/formula-language';
import {formatCellDisplay} from '@msheet/formula/display-format';

const sheetId = 'sheet-1', coord = {row: 0, col: 0};
it.each(['row', 'column'] as const)('DUR-b overflow masks an inherited %s time format and restores history', async axis => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.formatRanges', sheetId, ranges: [{start: coord,
      end: axis === 'row' ? {row: 0, col: 16383} : {row: 1048575, col: 0}}], format: {displayFormat: 'h:mm'}})).status).toBe('committed');
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: 'cells.write', sheetId, writes: [{...coord, input: '1:75'}]});
    expect(result.status).toBe('committed'); if (result.status !== 'committed') throw Error(result.status);
    const snapshot = runtime.snapshot(), cell = snapshot.cell(sheetId, coord)!;
    expect(cell.format).toEqual({});
    expect(snapshot.authoredFormat(sheetId, coord)).toEqual({});
    expect(cell.value).toEqual({kind: 'number', value: 0.09375});
    expect(cell.source).toEqual({kind: 'number', fractionDigits: 0, isPercent: false});
    expect(snapshot.cellEditorInput(sheetId, coord)).toBe('0.09375');
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(1);
    expect(snapshot.document().sheets[sheetId].cells[0].data.format).toEqual({});
    expect(formatCellDisplay({input: cell.input, value: cell.value, format: cell.format}, 'en-US').text).toBe('0.09375');
    await runtime.restore(result.commit.history, 'undo'); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, 'redo'); expect(runtime.snapshot().document()).toEqual(snapshot.document());
  } finally {runtime.dispose();}
});

it.each(['en-US', 'fr-FR'])('DUR-b commits lossless literals and keeps unchanged F2 duration in %s', async locale => {
  const runtime = createWorkbookRuntime({settings: {locale}}, error => {throw error;});
  try {
    const fraction = locale === 'fr-FR' ? '12:30,5' : '12:30.5';
    expect((await runtime.execute({kind: 'cells.write', sheetId, writes: ['30:00', fraction, '1:75'].map((input, row) => ({row, col: 0, input}))})).status).toBe('committed');
    const snapshot = runtime.snapshot(), cells = snapshot.document().sheets[sheetId].cells;
    expect(cells).toHaveLength(3);
    expect([0, 1, 2].map(row => snapshot.cell(sheetId, {row, col: 0})?.value)).toEqual([
      {kind: 'number', value: 1.25}, {kind: 'number', value: 750.5/86400}, {kind: 'number', value: 0.09375},
    ]);
    expect(cells.map(cell => cell.data.content.kind === 'literal' ? cell.data.content.input : '')).toEqual([
      '30:00:00', locale === 'fr-FR' ? '0:12:30,5' : '0:12:30.5', locale === 'fr-FR' ? '0,09375' : '0.09375',
    ]);
    for (const cell of cells) {
      if (cell.data.content.kind !== 'literal') throw Error('Expected literal');
      expect(createCellDataFromInput(cell.data.content.input, {locale, format: cell.data.format}).value)
        .toEqual(snapshot.cell(sheetId, {row: cell.row, col: cell.col})?.value);
    }
    const loaded = loadWorkbookRuntime(snapshot.document(), {}, error => {throw error;});
    expect(loaded.status).toBe('loaded');
    if (loaded.status !== 'loaded') throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(snapshot.document());} finally {loaded.runtime.dispose();}
    // DUR-a owns elapsed-kind inference: today's F2 spelling remains numeric.
    expect(snapshot.cellEditorInput(sheetId, coord)).toBe(locale === 'fr-FR' ? '1,25' : '1.25');
    expect(snapshot.cellEditorInput(sheetId, {row: 1, col: 0})).toBe(locale === 'fr-FR' ? '0:12:31' : '12:12:31 AM');
    expect(snapshot.cellEditorInput(sheetId, {row: 2, col: 0})).toBe(locale === 'fr-FR' ? '0,09375' : '0.09375');
    const duration = snapshot.cell(sheetId, coord)!;
    expect(formatCellDisplay({input: duration.input, value: duration.value, format: duration.format}, locale).text).toBe('30:00:00');
    expect((await runtime.execute({kind: 'cells.edit', sheetId, ...coord, input: snapshot.cellEditorInput(sheetId, coord)})).status).toBe('committed');
    expect(runtime.snapshot().cell(sheetId, coord)).toMatchObject({value: {kind: 'number', value: 1.25}, format: {displayFormat: '[h]:mm:ss'}});
  } finally {runtime.dispose();}
});

it.each([
  {name: 'fractional seconds', seeds: ['12:30.5', '12:31.5'], inputs: ['0:12:32.5', '0:12:33.5'],
    values: [752.5/86400, 753.5/86400], displayFormat: 'mm:ss.0'},
  {name: 'elapsed hours', seeds: ['30:00', '31:00'], inputs: ['32:00:00', '33:00:00'],
    values: [32/24, 33/24], displayFormat: '[h]:mm:ss'},
])('DUR-b autofill stores lossless $name literals', async ({seeds, inputs, values, displayFormat}) => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.write', sheetId,
      writes: seeds.map((input, row) => ({row, col: 0, input}))})).status).toBe('committed');
    expect((await runtime.execute({kind: 'range.autofill', sheetId,
      source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}})).status).toBe('committed');
    const snapshot = runtime.snapshot(), cells = snapshot.document().sheets[sheetId].cells;
    expect(cells).toHaveLength(4);
    const generated = cells.filter(cell => cell.row >= 2);
    expect(generated).toHaveLength(2);
    expect(generated.map(cell => cell.data.content)).toEqual(inputs.map((input, index) => ({
      kind: 'literal', input, value: {kind: 'number', value: values[index]},
      source: {kind: 'temporal', temporalKind: 'time'},
    })));
    for (const {row, col, data} of generated) {
      const cell = snapshot.cell(sheetId, {row, col})!;
      expect(cell.format).toEqual({displayFormat});
      if (data.content.kind !== 'literal') throw Error('Expected literal');
      const reparsed = createCellDataFromInput(data.content.input, {locale: 'en-US'});
      expect(reparsed.value).toEqual(cell.value);
      expect(reparsed.format).toEqual({displayFormat});
    }
  } finally {runtime.dispose();}
});

it('DUR-b date plus duration masks an inherited column time format', async () => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.formatRanges', sheetId,
      ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat: 'h:mm'}})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.write', sheetId,
      writes: [{...coord, input: '1/2/2024 30:00'}]})).status).toBe('committed');
    const snapshot = runtime.snapshot();
    expect(snapshot.cell(sheetId, coord)).toMatchObject({input: '45294.25',
      value: {kind: 'number', value: 45294.25}, source: {kind: 'number', fractionDigits: 0, isPercent: false}, format: {}});
    expect(snapshot.authoredFormat(sheetId, coord)).toEqual({});
    const cells = snapshot.document().sheets[sheetId].cells;
    expect(cells).toHaveLength(1);
    expect(cells[0].data.format).toEqual({});
  } finally {runtime.dispose();}
});

it('DUR-b temporal reconstruction preserves exact number-source series values', async () => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {...coord, input: '0.0000001'}, {row: 1, col: 0, input: '0.0000002'},
    ]})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.formatRanges', sheetId,
      ranges: [{start: coord, end: {row: 1, col: 0}}], format: {displayFormat: 'h:mm'}})).status).toBe('committed');
    expect((await runtime.execute({kind: 'range.autofill', sheetId,
      source: {start: coord, end: {row: 1, col: 0}}, target: {row: 2, col: 0}})).status).toBe('committed');
    const snapshot = runtime.snapshot();
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(3);
    expect(snapshot.cell(sheetId, {row: 2, col: 0})).toMatchObject({
      value: {kind: 'number', value: 0.0000003}, source: {kind: 'number', fractionDigits: 0, isPercent: false},
      format: {displayFormat: 'h:mm'},
    });
  } finally {runtime.dispose();}
});


it.each([
  {name: 'time', seeds: [0.123456789, 0.223456789], expected: 0.32345678899999997,
    displayFormat: 'h:mm', input: '7:45:46.667'},
  {name: 'date-time', seeds: [45293.123456789, 45293.223456789], expected: 45293.323456788996,
    displayFormat: 'm/d/yy h:mm', input: '1/2/2024 7:45:46.667'},
])('DUR-b native temporal $name autofill preserves arithmetic precision', async ({seeds, expected, displayFormat, input}) => {
  const empty = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  const document = empty.snapshot().document();
  empty.dispose();
  const loaded = loadWorkbookRuntime({...document, results: {...document.results, cells: {...document.results.cells,
    [sheetId]: seeds.map((value, row) => ({row, col: 0, data: {value: {kind: 'number' as const, value}}})),
  }}, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    cells: seeds.map((value, row) => ({row, col: 0, data: {format: {displayFormat}, content: {
      kind: 'literal' as const, input: String(value), value: {kind: 'number' as const, value},
      source: {kind: 'temporal' as const, temporalKind: 'time' as const},
    }}})),
  }}}, {}, error => {throw error;});
  expect(loaded.status).toBe('loaded');
  if (loaded.status !== 'loaded') throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect((await runtime.execute({kind: 'range.autofill', sheetId,
      source: {start: coord, end: {row: 1, col: 0}}, target: {row: 2, col: 0}})).status).toBe('committed');
    const snapshot = runtime.snapshot();
    const cells = snapshot.document().sheets[sheetId].cells;
    expect(cells).toHaveLength(3);
    const generated = snapshot.cell(sheetId, {row: 2, col: 0})!;
    expect(generated.value).toEqual({kind: 'number', value: expected});
    if (typeof generated.value !== 'object' || generated.value?.kind !== 'number') throw Error('Expected number');
    expect(generated.value.value).toBe(expected);
    expect(generated.input).toBe(input);
    expect(generated.source).toEqual({kind: 'temporal', temporalKind: 'time'});
    expect(generated.format).toEqual({displayFormat});
    expect(cells[2].data.content).toEqual({kind: 'literal', input, value: {kind: 'number', value: expected},
      source: {kind: 'temporal', temporalKind: 'time'}});
  } finally {runtime.dispose();}
});

it('DUR-b negative fractional autofill stores a valid numeric spelling', async () => {
  const runtime = createWorkbookRuntime({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.write', sheetId,
      writes: ['0:00:01.5', '0:00:00.5'].map((input, row) => ({row, col: 0, input}))})).status).toBe('committed');
    expect((await runtime.execute({kind: 'range.autofill', sheetId,
      source: {start: coord, end: {row: 1, col: 0}}, target: {row: 2, col: 0}})).status).toBe('committed');
    const snapshot = runtime.snapshot();
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(3);
    const cell = snapshot.cell(sheetId, {row: 2, col: 0})!;
    expect(cell.value).toEqual({kind: 'number', value: -0.000005787037037037039});
    expect(cell.input).toBe('-0.000005787037037037039');
    expect(cell.format).toEqual({displayFormat: 'mm:ss.0'});
    expect(cell.source).toEqual({kind: 'temporal', temporalKind: 'time'});
    expect(createCellDataFromInput(cell.input, {locale: 'en-US', format: cell.format}).value).toEqual(cell.value);
  } finally {runtime.dispose();}
});
