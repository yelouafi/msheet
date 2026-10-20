import {expect, it} from 'vitest';
import exchange from './fixtures/explicit-at-excel-exchange.json';
import {decodeBase64} from '../binary-base64';
import {createWorkbookRuntime, loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from '@msheet/ooxml';
import {RuntimeWorkbookXlsxAdapter} from '../runtime';

it('reopens the selected-reference Source/Report regression natively and through XLSX, then edits', async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: 'sheet.rename', sheetId: 'sheet-1', name: 'Source'})).status).toBe('committed');
    expect((await runtime.execute({kind: 'sheet.create', name: 'Report'})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
      {row: 0, col: 0, input: '10'}, {row: 1, col: 0, input: '=Report!D1'}, {row: 2, col: 0, input: '30'},
    ]})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.write', sheetId: 'sheet-2', writes: [
      {row: 0, col: 3, input: '=@Source!A1:A3'}, {row: 0, col: 4, input: '=LET(x,Source!A1:A3,@x)'},
      {row: 0, col: 5, input: '=LAMBDA(x,@x)(Source!A1:A3)'},
    ]})).status).toBe('committed');
    const original = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter(options);
    const exported = await adapter.export(original); expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes); expect(imported.diagnostics).toEqual([]);
    for (const document of [original, imported.document]) {
      const loaded = loadWorkbookRuntime(document, options, () => {});
      expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
      try {
        const values = () => [3, 4, 5].map(col => loaded.runtime.snapshot().cell('sheet-2', {row: 0, col})?.value);
        expect(values()).toEqual(Array(3).fill({kind: 'number', value: 10}));
        expect((await loaded.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 0, col: 0, input: '40'}]})).status).toBe('committed');
        expect(values()).toEqual(Array(3).fill({kind: 'number', value: 40}));
        expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 0})?.value).toEqual({kind: 'number', value: 40});
      } finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});

it('keeps untouched Excel resaves separate from repaired Excel-edited legacy formulas', async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, adapter = new RuntimeWorkbookXlsxAdapter(options);
  for (const [file, base64] of Object.entries(exchange)) {
    const bytes = decodeBase64(base64)!;
    const archive = await readOoxmlArchive(bytes), xml = new TextDecoder().decode(archive.parts.get('xl/worksheets/sheet1.xml'));
    const imported = await adapter.import(bytes);
    const edited = file === 'explicit-at-excel-edited.xlsx';
    if (edited) {
      // Actual Excel 16.114 edits removed SINGLE but retained IIE semantics.
      expect(xml).toContain('<c r="D2"><f>A1:A2</f><v>22</v></c>');
      expect(xml).toContain('<c r="G2"><f>A1:A3</f><v>22</v></c>');
    } else {
      expect(xml).toContain('_xlfn.SINGLE(A1:A3)');
      expect(imported.diagnostics.filter(item => item.code === 'formula-result')).toEqual([]);
    }
    expect(imported.diagnostics.filter(item => item.code === 'formula-result')).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 4})?.value).toEqual({kind: 'number', value: 2});
      expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 3})?.value).toEqual({kind: 'number', value: 22});
      if (edited) {
        expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 3})?.input).toBe('=@(A1:A2)');
        expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 6})?.input).toBe('=@(A1:A3)');
        expect(loaded.runtime.snapshot().cell('sheet-1', {row: 2, col: 3})).toBeUndefined();
        expect((await loaded.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 1, col: 0, input: '40'}]})).status).toBe('committed');
        expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 6})?.value).toEqual({kind: 'number', value: 40});
      }
    } finally {loaded.runtime.dispose();}
  }
});

it('reopens explicit @ references, arrays, local bindings and a user SINGLE callable, then edits', async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, runtime = createWorkbookRuntime(options, () => {});
  const adapter = new RuntimeWorkbookXlsxAdapter(options);
  try {
    expect((await runtime.execute({kind: 'name.setFormula', name: 'SINGLE', sheetId: 'sheet-1', baseCell: {row: 0, col: 0}, refersTo: '=LAMBDA(x,x+1)'})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
      {row: 0, col: 2, input: '3'}, {row: 0, col: 0, input: '=SEQUENCE(C1,1,10)'}, {row: 1, col: 3, input: '=@A1#'},
      {row: 1, col: 4, input: '=@SEQUENCE(C1,1,10)'}, {row: 1, col: 5, input: '=@IF(TRUE,A1#,0)'},
      {row: 1, col: 6, input: '=LET(x,A1#,@x)'}, {row: 1, col: 7, input: '=ROW(@A1#)'},
      {row: 1, col: 8, input: '=ISREF(@A1#)'}, {row: 1, col: 9, input: '=SINGLE(2)'},
    ]})).status).toBe('committed');
    const native = loadWorkbookRuntime(runtime.snapshot().document(), options, () => {});
    expect(native.status).toBe('loaded'); if (native.status !== 'loaded') throw Error(native.message);
    expect(native.runtime.snapshot().document()).toEqual(runtime.snapshot().document()); native.runtime.dispose();
    const exported = await adapter.export(runtime.snapshot().document()); expect(exported.diagnostics).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes), xml = new TextDecoder().decode(archive.parts.get('xl/worksheets/sheet1.xml'));
    expect(xml).toContain('_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))');
    expect(xml).toContain('_xlfn.SINGLE(_xlfn.SEQUENCE(C1,1,10))');
    expect(xml).toContain('_xlfn.LET(_xlpm.x,_xlfn.ANCHORARRAY(A1),_xlfn.SINGLE(_xlpm.x))');
    expect(xml).toContain('SINGLE(2)');
    const imported = await adapter.import(exported.bytes); expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    try {
      const results = () => [3, 4, 5, 6, 7, 8, 9].map(col => loaded.runtime.snapshot().cell('sheet-1', {row: 1, col})?.value);
      expect(results()).toEqual([11, 10, 11, 11, 2, true, 3].map(value => typeof value === 'boolean' ? value : {kind: 'number', value}));
      expect((await loaded.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 0, col: 2, input: '1'}]})).status).toBe('committed');
      expect(results()).toEqual([10, 10, 10, 10, 1, true, 3].map(value => typeof value === 'boolean' ? value : {kind: 'number', value}));
      expect((await loaded.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 2, col: 0, input: 'x'}, {row: 0, col: 2, input: '3'}]})).status).toBe('committed');
      expect(results()[0]).toEqual({kind: 'error', type: '#SPILL!'});
      expect((await loaded.runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 2, col: 0, input: ''}]})).status).toBe('committed');
      expect(results()[0]).toEqual({kind: 'number', value: 11});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

// A compact reserved call is atomic even when Excel omits redundant grouping.
it('imports compact SINGLE as a colon endpoint without extending its operand', async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
      {row: 0, col: 0, input: '11'}, {row: 1, col: 0, input: '22'}, {row: 2, col: 0, input: '33'}, {row: 2, col: 1, input: '34'},
      {row: 1, col: 3, input: '=SUM((@A1:A3):B3)'},
    ]})).status).toBe('committed');
    expect(runtime.snapshot().cell('sheet-1', {row: 1, col: 3})?.value).toEqual({kind: 'number', value: 89});
    const adapter = new RuntimeWorkbookXlsxAdapter(options), exported = await adapter.export(runtime.snapshot().document());
    const archive = await readOoxmlArchive(exported.bytes), part = 'xl/worksheets/sheet1.xml';
    const xml = new TextDecoder().decode(archive.parts.get(part));
    expect(xml).toContain('SUM((_xlfn.SINGLE(A1:A3)):B3)');
    const parts = new Map(archive.parts);
    parts.set(part, new TextEncoder().encode(xml.replace('SUM((_xlfn.SINGLE(A1:A3)):B3)', 'SUM(_xlfn.SINGLE(A1:A3):B3)')));
    const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().cell('sheet-1', {row: 1, col: 3})?.value).toEqual({kind: 'number', value: 89});}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
