import {expect, it} from 'vitest';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from '../index';

it('preserves @ through names, relative/absolute copy/fill, axis edits, rename and history', async () => {
  const options = {rows: 30, cols: 15, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result.status).toBe('committed'); return result;};
  const cell = (row: number, col = 3) => runtime.snapshot().cell('sheet-2', {row, col});
  const consistent = () => {
    const doc = runtime.snapshot().document(), loaded = loadWorkbookRuntime(doc, options, () => {});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(doc); loaded.runtime.dispose();
  };
  try {
    await commit({kind: 'sheet.create', name: 'Report'});
    await commit({kind: 'cells.write', sheetId: 'sheet-1', writes: [10, 20, 30].map((n, row) => ({row, col: 0, input: String(n)}))});
    await commit({kind: 'name.setRange', name: 'Values', sheetId: 'sheet-1', start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    await commit({kind: 'name.setFormula', name: 'ValueFormula', sheetId: 'sheet-1', baseCell: {row: 0, col: 0}, refersTo: '=IF(TRUE,Sheet1!$A$1:$A$3,0)'});
    await commit({kind: 'cells.write', sheetId: 'sheet-2', writes: [
      {row: 0, col: 3, input: '=@Sheet1!$A$1:$A$3'}, {row: 1, col: 4, input: '=@Values'},
      {row: 1, col: 5, input: '=@ValueFormula'}, {row: 1, col: 6, input: '=LET(Values,7,@Values)'},
      {row: 1, col: 7, input: '=@Sheet1!A1:A3'},
    ]});
    expect([cell(1, 4)?.value, cell(1, 5)?.value, cell(1, 6)?.value]).toEqual([{kind: 'number', value: 20}, {kind: 'number', value: 20}, {kind: 'number', value: 7}]);
    await commit({kind: 'range.fill', sheetId: 'sheet-2', range: {start: {row: 0, col: 3}, end: {row: 2, col: 3}}, options: {kind: 'copy', direction: 'down'}});
    expect(cell(2)).toMatchObject({input: '=@Sheet1!$A$1:$A$3', value: {kind: 'number', value: 30}});
    await commit({kind: 'range.copy', sourceSheetId: 'sheet-2', targetSheetId: 'sheet-2', sourceRange: {start: {row: 1, col: 7}, end: {row: 1, col: 7}}, targetStart: {row: 2, col: 7}});
    expect(cell(2, 7)).toMatchObject({input: '=@Sheet1!A2:A4', value: {kind: 'number', value: 30}});
    const before = runtime.snapshot().document(), renamed = await commit({kind: 'sheet.rename', sheetId: 'sheet-1', name: 'At@Source'});
    expect(cell(1)).toMatchObject({input: "=@'At@Source'!$A$1:$A$3", value: {kind: 'number', value: 20}});
    if (renamed.status !== 'committed') throw Error('Expected commit');
    const after = runtime.snapshot().document();
    expect((await runtime.restore(renamed.commit.history, 'undo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(renamed.commit.history, 'redo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(after);
    for (const axis of ['row', 'column'] as const) {
      const prior = runtime.snapshot().document();
      const edited = await commit({kind: 'sheet.spliceAxis', sheetId: 'sheet-1', axis, operation: 'insert', index: 0, count: 1});
      expect(cell(1)).toMatchObject(axis === 'row' ? {input: "=@'At@Source'!$A$2:$A$4", value: {kind: 'number', value: 10}} : {input: "=@'At@Source'!$B$1:$B$3", value: {kind: 'number', value: 20}});
      consistent(); if (edited.status !== 'committed') throw Error('Expected commit');
      expect((await runtime.restore(edited.commit.history, 'undo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(prior);
    }
    const deleted = await commit({kind: 'sheet.spliceAxis', sheetId: 'sheet-1', axis: 'column', operation: 'delete', index: 0, count: 1});
    expect(cell(1)?.value).toEqual({kind: 'error', type: '#REF!'});
    if (deleted.status !== 'committed') throw Error('Expected commit');
    await runtime.restore(deleted.commit.history, 'undo'); consistent();
  } finally {runtime.dispose();}
});
