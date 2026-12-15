import {encodeXlsxCoreWorkbook, readXlsx} from '@msheet/xlsx';
import {writeOoxmlArchive} from '@msheet/ooxml';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {RuntimeWorkbookXlsxAdapter} from '../runtime';
import {expect, it, vi} from 'vitest';
import {coreValueToCellValue, serialToIso} from '../xlsx-codec-cells-styles';
import {WarningBag} from '../xlsx-codec-shared';
import {formulaResultFixture} from './fixtures/formula-result-ooxml';

it('imports raw t=d archive cells through the app adapter on the Excel calendar', async () => {
  const bytes = await formulaResultFixture([{name: 'Generated', cells: `<row r="1">
    <c r="A1" t="d"><v>1900-01-01T00:00:00.000Z</v></c>
    <c r="B1" t="d"><v>1900-02-28T18:00:00.000Z</v></c>
    <c r="C1" t="d"><v>1900-03-01T00:00:00.000Z</v></c>
    <c r="D1" t="d"><v>2024-01-01T00:00:00.000Z</v></c>
  </row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(bytes);
  expect(imported.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect(snapshot.sheets).toHaveLength(1);
    expect(snapshot.cells('sheet-1', {start: {row: 0, col: 0}, end: {row: 0, col: 3}})
      .map(({row, col, cell}) => ({row, col, value: cell.value}))).toEqual([
        {row: 0, col: 0, value: {kind: 'number', value: 1}},
        {row: 0, col: 1, value: {kind: 'number', value: 59.75}},
        {row: 0, col: 2, value: {kind: 'number', value: 61}},
        {row: 0, col: 3, value: {kind: 'number', value: 45292}},
      ]);
  } finally {loaded.runtime.dispose();}
});

it('rejects the fictitious leap day at the standalone t=d archive validator (deferred)', async () => {
  const bytes = await formulaResultFixture([{name: 'Generated', cells:
    '<row r="1"><c r="A1" t="d"><v>1900-02-29T00:00:00.000Z</v></c></row>'}]);
  await expect(readXlsx(bytes)).rejects.toMatchObject({
    code: 'invalid-file', message: 'A date cell must contain a valid ISO-8601 date-time.',
  });
});

it.each([
  ['1900-01-01T00:00:00.000Z', 1], ['1900-02-29T00:00:00.000Z', 60],
  ['1900-03-01T00:00:00.000Z', 61], ['1899-12-31T00:00:00.000Z', 0],
  ['1899-12-30T00:00:00.000Z', -1], ['1900-02-29T18:00:00.000Z', 60.75],
] as const)('XLSX ISO import/export uses Excel calendar for %s', (iso, serial) => {
  expect(coreValueToCellValue({kind: 'date', value: iso}, new WarningBag(), 'Generated', '1900', true))
    .toEqual({kind: 'number', value: serial});
  expect(serialToIso(serial)).toBe(iso);
});

it.each([
  ['0000-01-01T00:00:00.000Z', -693960], ['0001-01-01T00:00:00.000Z', -693594],
  ['0099-01-01T00:00:00.000Z', -657800],
] as const)('preserves the pre-1900 ISO extension for literal year %s', (iso, serial) => {
  expect(coreValueToCellValue({kind: 'date', value: iso}, new WarningBag(), 'Generated', '1900', true))
    .toEqual({kind: 'number', value: serial});
  expect(serialToIso(serial)).toBe(iso);
});
it('retains the existing ISO millisecond truncation for modern serials', () => {
  expect(serialToIso(45293.12345678)).toBe('2024-01-02T02:57:46.665Z');
});

it('imports a generated t=d archive with literal year 0001 as a finite extension serial', async () => {
  const archive = encodeXlsxCoreWorkbook({dateSystem: '1900', calculationMode: 'automatic', fullCalculationOnLoad: true,
    styles: [{numberFormat: 'yyyy-mm-dd'}], sheets: [{name: 'Generated', visibility: 'visible', showGridlines: true,
      frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [], cells: [
        {row: 0, col: 0, styleIndex: 0, value: {kind: 'date', value: '0001-01-01T00:00:00.000Z'}},
      ]}]});
  const imported = await new RuntimeWorkbookXlsxAdapter({}).import(await writeOoxmlArchive(archive));
  const loaded = loadWorkbookRuntime(imported.document, {}, e => {throw e;});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect(snapshot.cells('sheet-1', {start: {row: 0, col: 0}, end: {row: 0, col: 0}})).toHaveLength(1);
    expect(snapshot.cell('sheet-1', {row: 0, col: 0})).toMatchObject({value: {kind: 'number', value: -693594}, source: {kind: 'temporal', temporalKind: 'date'}});
    expect(serialToIso(-693594)).toBe('0001-01-01T00:00:00.000Z');
  } finally {loaded.runtime.dispose();}
});

it.each(['UTC', 'America/Los_Angeles', 'Asia/Tokyo'])
('reads offset-less ISO datetimes as UTC and honors explicit offsets in host zone %s', async timeZone => {
  vi.stubEnv('TZ', timeZone);
  try {
    // Pin the codec too: the standalone reader normalizes both forms before the adapter sees them.
    expect(coreValueToCellValue({kind: 'date', value: '2024-01-01T06:00:00'}, new WarningBag(), 'Generated', '1900', true))
      .toEqual({kind: 'number', value: 45292.25});
    expect(coreValueToCellValue({kind: 'date', value: '2024-01-01T06:00:00+03:00'}, new WarningBag(), 'Generated', '1900', true))
      .toEqual({kind: 'number', value: 45292.125});
    const bytes = await formulaResultFixture([{name: 'Generated', cells: `<row r="1">
      <c r="A1" t="d"><v>2024-01-01T06:00:00</v></c>
      <c r="B1" t="d"><v>2024-01-01T06:00:00+03:00</v></c>
    </row>`}]);
    const imported = await new RuntimeWorkbookXlsxAdapter({}).import(bytes);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot();
      expect(snapshot.sheets).toHaveLength(1);
      const cells = snapshot.cells('sheet-1', {start: {row: 0, col: 0}, end: {row: 0, col: 1}});
      expect(cells).toHaveLength(2);
      expect(cells.map(({cell}) => cell.value)).toEqual([
        {kind: 'number', value: 45292.25}, {kind: 'number', value: 45292.125},
      ]);
      expect(cells.map(({cell}) => cell.source)).toEqual([
        {kind: 'temporal', temporalKind: 'date-time'}, {kind: 'temporal', temporalKind: 'date-time'},
      ]);
    } finally {loaded.runtime.dispose();}
  } finally {
    vi.unstubAllEnvs();
  }
});
