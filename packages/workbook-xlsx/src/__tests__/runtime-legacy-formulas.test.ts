import {expect, it} from 'vitest';
import {readXlsx} from '@msheet/xlsx';
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from '@msheet/ooxml';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import contexts from './fixtures/legacy-excel-contexts.json';
import tableFixture from './fixtures/import-table-overrides.json';
import {decodeBase64} from '../binary-base64';
import {RuntimeWorkbookXlsxAdapter} from '../runtime';
import {lowerLegacyCellFormula} from '../runtime-xlsx-legacy-formulas';

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const adapter = new RuntimeWorkbookXlsxAdapter(options);
const bytes = (file: keyof typeof contexts) => decodeBase64(contexts[file])!;

// Excel 16.114, 2026-10-20: actual Formula/Formula2 edits and XLSX saves.
// Formula2 translations and values were read independently from local Excel.
it.each([
  ['=A1:A3', '=@(A1:A3)'],
  ["='Source Sheet'!$A$1:$A$3", "=@('Source Sheet'!$A$1:$A$3)"],
  ['=SQRT(A1:A3)', '=SQRT(@(A1:A3))'],
  ['=SUM(A1:A3)', '=SUM(A1:A3)'],
  ['=+A1:A4', '=+@(A1:A4)'],
  ['=SUM(+A1:A3)', '=SUM(+@(A1:A3))'],
  ['=SUM(A1:A3*2)', '=SUM(@(A1:A3)*2)'],
  ['=SUM(SQRT(A1:A3))', '=SUM(SQRT(@(A1:A3)))'],
  ['=SUMPRODUCT(A1:A3*2)', '=SUMPRODUCT(A1:A3*2)'],
  ['=A1:A3*A1:A3', '=@(A1:A3)*@(A1:A3)'],
  ['=ROW(A1:A3)', '=@(ROW(A1:A3))'],
  ['=SUM(ROW(A1:A3))', '=SUM(@(ROW(A1:A3)))'],
  ['=IF(TRUE,A1:A3,0)', '=@(IF(TRUE,A1:A3,0))'],
  ['=SUM(IF(TRUE,A1:A3,0))', '=SUM(IF(TRUE,A1:A3,0))'],
  ['=IF(TRUE,A1:A3+0,0)', '=IF(TRUE,@(A1:A3)+0,0)'],
  ['=SUM(IF(TRUE,A1:A3+0,0))', '=SUM(IF(TRUE,@(A1:A3)+0,0))'],
  ['=SUM(IF(TRUE,A1:A3,0)*2)', '=SUM(@(IF(TRUE,A1:A3,0))*2)'],
  ['=INDEX(A1:A3,0)', '=@(INDEX(A1:A3,0))'],
  ['=SUM(INDEX(A1:A3,0))', '=SUM(INDEX(A1:A3,0))'],
  ['=INDEX(A1:C3,B1:B3,C1:C3)', '=@(INDEX(A1:C3,@(B1:B3),@(C1:C3)))'],
  ['=SUM(INDEX(A1:C3,B1:B3,C1:C3))', '=SUM(INDEX(A1:C3,@(B1:B3),@(C1:C3)))'],
  ['=SEQUENCE(3)', '=@(SEQUENCE(3))'],
  ['=SUM(SEQUENCE(3))', '=SUM(SEQUENCE(3))'],
  ['=SUM(SEQUENCE(3)*2)', '=SUM(SEQUENCE(3)*2)'],
  ['=ABS(A1:A3)', '=ABS(@(A1:A3))'],
  ['=A1:A3+SUM(A1:A3)', '=@(A1:A3)+SUM(A1:A3)'],
  ['=IF(A1:A3>0,A1:A3,0)', '=@(IF(@(A1:A3)>0,A1:A3,0))'],
  ['={1;2;3}*A1:A3', '=@({1;2;3})*@(A1:A3)'],
  ['=@SQRT(A1:A3)', '=@SQRT(A1:A3)'],
  ['=SUM(@A1:A3)', '=SUM(@A1:A3)'],
  ['=1 + SQRT((A1:A3))', '=1 + SQRT(@((A1:A3)))'],
])('lowers the verified IIE context %s', (source, expected) => {
  expect(lowerLegacyCellFormula(source)).toBe(expected);
});

it.each([
  '=SUM(A1:A3)+INDIRECT("A1:A3")', '=LEN("abc")', '=SQRT({11;22;33})',
  '=SUM(IF({TRUE;FALSE},A1:A3,0))', '=IF(TRUE,{1;2;3},0)',
  '=INDEX({1;2;3},0)', '=INDEX(A1:C3,1,1,2)', '=SUM(NamedRange)', '=SUM(A1#)',
  '=SUM({1;2;3}*A1:A3)',
  '=SUM({1;2;3}*-A1:A3)', '=SUM({1;2;3}*(A1:A3+0))',
  '=SUM({1;2;3}*SQRT(A1:A3))', '=SUM({1;2;3}*A1:A3%)',
])('leaves the entire unverified formula unchanged at the adapter boundary: %s', source => {
  expect(lowerLegacyCellFormula(source)).toBeNull();
});

it('expands real Excel relative shared formulas before applying cell-local IIE', async () => {
  const input = bytes('contexts-shared-fill.xlsx'), raw = await readXlsx(input);
  const archive = await readOoxmlArchive(input);
  expect(new TextDecoder().decode(archive.parts.get('xl/worksheets/sheet1.xml'))).toContain('<f t="shared" ref="G11:G20" si="0">A2:A101</f>');
  const cells = raw.workbook.sheets[0].cells;
  expect(cells.find(cell => cell.row === 10 && cell.col === 6)?.formula).toEqual({kind: 'ordinary', expression: 'A2:A101'});
  expect(cells.find(cell => cell.row === 19 && cell.col === 6)?.formula).toEqual({kind: 'ordinary', expression: 'A11:A110'});
  const imported = await adapter.import(input);
  expect(imported.diagnostics.filter(item => item.code === 'formula-result')).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    expect([9,10,19].map(row => loaded.runtime.snapshot().cell('sheet-1', {row, col: 6})?.value)).toEqual([100,110,0].map(value => ({kind: 'number', value})));
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 19, col: 6})?.input).toBe('=@(A11:A110)');
    expect((await loaded.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 10, col: 0, input: '121'}]})).status).toBe('committed');
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 10, col: 6})?.value).toEqual({kind: 'number', value: 121});
  } finally {loaded.runtime.dispose();}
});

it('retains array-constant arithmetic evidence without treating unsupported IF arrays as fixed', async () => {
  const imported = await adapter.import(bytes('contexts-array-arithmetic.xlsx'));
  expect(imported.diagnostics).toContainEqual(expect.objectContaining({code: 'unsupported-content', message: expect.stringContaining('2 legacy cell formula(s)')}));
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    expect([6,7,8].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.value)).toEqual([22,12,44].map(value => ({kind:'number',value})));
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 9})?.input).toBe('=IF(TRUE,{1;2;3},0)');
  } finally {loaded.runtime.dispose();}
});

it('distinguishes singleton array evaluation from the same ordinary expression with the same cache', async () => {
  const archive = await readOoxmlArchive(bytes('contexts-excel-edited.xlsx')), path = 'xl/worksheets/sheet1.xml';
  const xml = new TextDecoder().decode(archive.parts.get(path));
  for (const kind of ['ordinary','array','dynamic-array']) {
    const parts = new Map(archive.parts);
    const formula = kind === 'ordinary' ? '<f>SUM(A1:A3+0)</f>' : '<f t="array" ref="P2">SUM(A1:A3+0)</f>';
    parts.set(path, new TextEncoder().encode(xml.replace(/<c r="P2"[^>]*>.*?<\/c>/, `<c r="P2"${kind === 'dynamic-array' ? ' cm="1"' : ''}>${formula}<v>66</v></c>`)));
    const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 15})?.input).toBe(kind === 'ordinary' ? '=SUM(@(A1:A3)+0)' : '=SUM(A1:A3+0)');
      expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 15})?.value).toEqual({kind:'number',value:kind === 'ordinary' ? 22 : 66});
    } finally {loaded.runtime.dispose();}
  }
});

it('does not rewrite computations already inside explicit @ or force-array SUMPRODUCT', () => {
  expect(lowerLegacyCellFormula('=SUM(@LAMBDA(x,x)(A1:A3))')).toBe('=SUM(@LAMBDA(x,x)(A1:A3))');
  expect(lowerLegacyCellFormula('=SUMPRODUCT(IF(A1:A3>0,A1:A3,0))')).toBe('=SUMPRODUCT(IF(A1:A3>0,A1:A3,0))');
});

it('decodes cell-local ordinary, shared, CSE and dynamic-array metadata without using cache values', async () => {
  const core = await readXlsx(bytes('contexts-excel-edited.xlsx'));
  const cells = core.workbook.sheets[0].cells;
  const formula = (row: number, col: number) => cells.find(cell => cell.row === row && cell.col === col)?.formula;
  expect(formula(1, 3)).toEqual({kind: 'ordinary', expression: 'A1:A2'});
  expect(formula(1, 9)).toEqual({kind: 'dynamic-array', expression: '(@(SQRT(A1:A3)))', reference: 'J2'});
  expect(formula(1, 15)).toEqual({kind: 'dynamic-array', expression: 'SUM(A1:A3+0)', reference: 'P2'});
  expect(formula(1, 23)).toEqual({kind: 'array', expression: 'A1:A3+0', reference: 'X2:X4'});
  expect(formula(9, 6)).toEqual({kind: 'ordinary', expression: '$A$1:$A$100'});
  expect(formula(19, 6)).toEqual({kind: 'ordinary', expression: '$A$1:$A$100'});
  const archive = await readOoxmlArchive(bytes('contexts-excel-edited.xlsx'));
  const xml = new TextDecoder().decode(archive.parts.get('xl/worksheets/sheet1.xml'));
  expect(xml).toContain('<f t="shared" ref="G10:G20" si="0">$A$1:$A$100</f>');
  expect(xml).toContain('<f t="shared" si="0"/>');
  expect(new TextDecoder().decode(archive.parts.get('xl/metadata.xml'))).toContain('dynamicArrayProperties fDynamic="1"');
});

it('repairs actual Excel-edited bare/scalar formulas while keeping range consumers and genuine arrays', async () => {
  const imported = await adapter.import(bytes('contexts-excel-edited.xlsx'));
  expect(imported.diagnostics.filter(item => item.message.includes('compute differently'))).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  const runtime = loaded.runtime;
  const cell = (row: number, col: number) => runtime.snapshot().cell('sheet-1', {row, col});
  try {
    expect([3, 6, 8, 10, 12, 14, 15, 16, 18, 19, 20].map(col => cell(1, col)?.value)).toEqual(
      [22, 22, 66, 22, 88, 2, 66, 22, 22, 1, 11].map(value => ({kind: 'number', value})));
    expect(cell(1, 7)?.value).toEqual({kind: 'number', value: 4.69041575982343});
    expect(cell(1, 9)?.value).toEqual({kind: 'number', value: 3.3166247903554});
    expect(cell(1, 11)?.value).toEqual({kind: 'number', value: 11});
    expect(cell(1, 7)?.input).toBe('=SQRT(@(A1:A3))');
    expect(cell(1, 8)?.input).toBe('=SUM(A1:A3)');
    expect(cell(1, 15)?.input).toBe('=SUM(A1:A3+0)');
    expect(cell(1, 23)?.input).toBe('=A1:A3+0');
    expect([1, 2, 3].map(row => cell(row, 23)?.value)).toEqual([11, 22, 33].map(value => ({kind: 'number', value})));
    expect([9, 10, 19].map(row => cell(row, 6)?.value)).toEqual(Array(3).fill({kind: 'number', value: 0}));
    expect(cell(2, 19)).toBeUndefined(); // Scalar SEQUENCE must not silently spill.
    expect((await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 1, col: 0, input: '49'}]})).status).toBe('committed');
    expect(cell(1, 7)?.value).toEqual({kind: 'number', value: 7});
    expect(cell(1, 8)?.value).toEqual({kind: 'number', value: 93});
    expect(cell(2, 21)?.value).toEqual({kind: 'number', value: 49});
    const native = runtime.snapshot().document();
    const exported = await adapter.export(native); expect(exported.diagnostics.map(item => item.code)).toEqual(['dimensions-approximated']);
    const reopened = await adapter.import(exported.bytes); expect(reopened.diagnostics.map(item => item.code)).toEqual(['dimensions-approximated']);
    for (const document of [native, reopened.document]) {
      const next = loadWorkbookRuntime(document, options, () => {});
      expect(next.status).toBe('loaded'); if (next.status !== 'loaded') throw Error(next.message);
      try {
        expect(next.runtime.snapshot().cell('sheet-1', {row: 1, col: 7})?.value).toEqual({kind: 'number', value: 7});
        expect((await next.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 1, col: 0, input: '64'}]})).status).toBe('committed');
        expect(next.runtime.snapshot().cell('sheet-1', {row: 1, col: 7})?.value).toEqual({kind: 'number', value: 8});
      } finally {next.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});

it('uses literal Excel IIE context results, including arithmetic inside range consumers', async () => {
  const imported = await adapter.import(bytes('contexts-legacy-entry.xlsx'));
  // Excel Y2=132 remains unverified by the mixed-array classifier. Z2 now
  // remains unverified too: SQRT value-array arguments are outside scalar slots.
  expect(imported.diagnostics.filter(item => item.code === 'formula-result')).toEqual([expect.objectContaining({message: expect.stringContaining('for example Y2)')})]);
  expect(imported.diagnostics).toContainEqual(expect.objectContaining({code: 'unsupported-content', message: expect.stringContaining('2 legacy cell formula(s)')}));
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    const values = [6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,25].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.value);
    expect(values).toEqual([22,4.69041575982343,66,44,4.69041575982343,132,484,1,1,22,66,22,66,1,6,22,88,3.3166247903554].map(value => ({kind: 'number', value})));
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 24})?.input).toBe('=SUM({1;2;3}*A1:A3)');
  } finally {loaded.runtime.dispose();}
});

it('supports verified INDEX selectors and scalar IF conditions, diagnoses array IF conditions without partial rewriting', async () => {
  const imported = await adapter.import(bytes('contexts-branch-index.xlsx'));
  expect(imported.diagnostics).toContainEqual(expect.objectContaining({code: 'unsupported-content', message: expect.stringContaining('2 legacy cell formula(s)')}));
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    expect([12,13,14,15,16,17,18].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.value)).toEqual([22,22,2,2,22,22,22].map(value => ({kind: 'number', value})));
    expect([6,7,8,9].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.input)).toEqual([
      '=@(IF(@(A1:A3)>15,A1:A3,0))', '=SUM(IF(@(A1:A3)>15,A1:A3,0))',
      '=IF(@(A1:A3),@(A1:A3)+0,0)', '=SUM(IF(@(A1:A3),@(A1:A3)+0,0))',
    ]);
    expect([6,7,8,9].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.value))
      .toEqual([22,66,22,22].map(value => ({kind: 'number', value})));
    expect([10,11].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.input)).toEqual([
      '=IF({TRUE;FALSE;TRUE},A1:A3,0)', '=SUM(IF({TRUE;FALSE;TRUE},A1:A3,0))',
    ]);
    const warnings = imported.diagnostics.filter(item => item.code === 'unsupported-content');
    expect(warnings).toHaveLength(1);
    expect(warnings[0].message).toContain('K2, L2');
  } finally {loaded.runtime.dispose();}
});

it('chooses syntax without caches and aggregates unknown contexts once per sheet', async () => {
  const archive = await readOoxmlArchive(bytes('contexts-excel-edited.xlsx'));
  const path = 'xl/worksheets/sheet1.xml';
  const xml = new TextDecoder().decode(archive.parts.get(path));
  const original = await adapter.import(bytes('contexts-excel-edited.xlsx'));
  for (const cache of ['', '<v>999</v>']) {
    const parts = new Map(archive.parts);
    parts.set(path, new TextEncoder().encode(xml.replace(/<v>[^<]*<\/v>/g, cache)));
    const changed = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
    const authored = (document: typeof changed.document) => document.sheets['sheet-1'].cells.filter(cell => cell.data.content.kind === 'formula').map(cell => cell.data.content);
    expect(authored(changed.document)).toEqual(authored(original.document));
  }
  const parts = new Map(archive.parts);
  parts.set(path, new TextEncoder().encode(xml.replace('<f>A1:A2</f>', '<f>SUM(A1:A3)+INDIRECT("A1:A3")</f>').replace('<f>A1:A3</f>', '<f>LEN("abc")</f>')));
  const unknown = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  const warnings = unknown.diagnostics.filter(item => item.message.includes('unverified implicit-intersection'));
  expect(warnings).toHaveLength(1);
  expect(warnings[0].message).toContain('2 legacy cell formula(s)');
  expect(warnings[0].message).toContain('D2, G2');
  expect(unknown.document.sheets['sheet-1'].cells.find(cell => cell.row === 1 && cell.col === 3)?.data.content).toEqual({kind: 'formula', formula: '=SUM(A1:A3)+INDIRECT("A1:A3")'});
});

it('warns when repaired table cells retain an unverified generation template', async () => {
  const archive = await readOoxmlArchive(decodeBase64(tableFixture.base64)!);
  const parts = new Map(archive.parts), path = 'xl/worksheets/sheet1.xml';
  const xml = new TextDecoder().decode(parts.get(path));
  parts.set(path, new TextEncoder().encode(xml.replace('<c r="C2"><v>6</v></c>', '<c r="C2"><f>SQRT($F$1:$F$100)</f></c>')
    .replace('<c r="C3"><v>12</v></c>', '<c r="C3"><f>SQRT($F$1:$F$100)</f></c>')
    .replace(/<row r="([1-4])">(.*?)<\/row>/g, (_match, row, cells) => `<row r="${row}">${cells}<c r="F${row}"><v>${({1:11,2:22,3:33,4:44} as Record<string,number>)[row]}</v></c></row>`)));
  const table = 'xl/tables/table1.xml';
  parts.set(table, new TextEncoder().encode(new TextDecoder().decode(parts.get(table)).replace('[@Qty]*2', 'SQRT($F$1:$F$100)')));
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(imported.diagnostics).toContainEqual(expect.objectContaining({code:'tables-and-filters', message:expect.stringContaining('table formula templates were retained unchanged')}));
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell('sheet-1', {row:1,col:2})?.value).toEqual({kind:'number',value:4.69041575982343});
    const tables = loaded.runtime.snapshot().document().tables;
    const id = Object.keys(tables)[0]; expect(Object.keys(tables)).toHaveLength(1);
    expect(tables[id].columns[2].calculatedFormula).toBe('=SQRT($F$1:$F$100)');
    // New rows are explicitly outside this cell-only repair; retain the
    // original template rather than asserting its wrong result as success.
    expect((await loaded.runtime.execute({kind:'table.resizeRows',tableId:id,bodyRows:3,newRowsPolicy:'preserve',totalsContentPolicy:'reject'})).status).toBe('committed');
    expect(loaded.runtime.snapshot().cell('sheet-1', {row:3,col:2})?.input).toBe('=SQRT($F$1:$F$100)');
  } finally {loaded.runtime.dispose();}
});

it.each([
  ['browser-excel-edited.xlsx', [64,8,108,21,2,216,128], '81', [81,9,125,250,162]],
  ['browser-second-excel-edited.xlsx', [100,10,144,21,2,288,200], '121', [121,11,165,330,242]],
] as const)('reimports actual Excel edit/save %s, retaining identical-text evaluation modes', async (file, before, input, after) => {
  const imported = await adapter.import(bytes(file));
  expect(imported.diagnostics.filter(item => item.code === 'formula-result' || item.code === 'unsupported-content')).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    const cell = (col: number) => loaded.runtime.snapshot().cell('sheet-1',{row:1,col});
    expect([3,7,8,12,13,16,17].map(col => cell(col)?.value)).toEqual(before.map(value => ({kind:'number',value})));
    expect(cell(16)?.input).toBe('=SUM(A1:A3*2)');
    expect(cell(17)?.input).toBe('=SUM(@(A1:A3)*2)');
    expect((await loaded.runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:1,col:0,input}]})).status).toBe('committed');
    expect([3,7,8,16,17].map(col => cell(col)?.value)).toEqual(after.map(value => ({kind:'number',value})));
  } finally {loaded.runtime.dispose();}
});

it('keeps Source/Report selected reads after Excel actually re-enters, edits and saves the reference', async () => {
  const imported = await adapter.import(bytes('source-report-excel-edited.xlsx'));
  expect(imported.diagnostics.filter(item => item.code === 'formula-result' || item.code === 'unsupported-content')).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    const values = () => [3,4,5,6].map(col => loaded.runtime.snapshot().cell('sheet-2',{row:0,col})?.value);
    expect(values()).toEqual(Array(4).fill({kind:'number',value:60}));
    expect(loaded.runtime.snapshot().cell('sheet-2',{row:0,col:3})?.input).toBe('=@(Source!A1:A3)');
    expect((await loaded.runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'70'}]})).status).toBe('committed');
    expect(values()).toEqual(Array(4).fill({kind:'number',value:70}));
    expect(loaded.runtime.snapshot().cell('sheet-1',{row:1,col:0})?.value).toEqual({kind:'number',value:70});
  } finally {loaded.runtime.dispose();}
});
