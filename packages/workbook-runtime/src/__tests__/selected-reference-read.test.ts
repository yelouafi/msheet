import {expect, it} from 'vitest';
import {ErrorType} from '@msheet/core/errors';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {CALCULATION_SEMANTICS_VERSION, createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from '../index';
const options = {rows: 30, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const write = (sheetId: string, values: [number, number, string][]): WorkbookCommand => ({kind: 'cells.write', sheetId,
  writes: values.map(([row, col, input]) => ({row, col, input}))});
const n = (value: number) => ({kind: 'number', value});
const e = (type: string) => ({kind: 'error', type});

it('identifies baseline-stamped false cycles as a calculation-semantics correction, preserving strict agreement', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: 'sheet.rename', sheetId: 'sheet-1', name: 'Source'})).status).toBe('committed');
    expect((await runtime.execute({kind: 'sheet.create', name: 'Report'})).status).toBe('committed');
    expect((await runtime.execute(write('sheet-1', [[0, 0, '10'], [1, 0, '=Report!D1']]))).status).toBe('committed');
    expect((await runtime.execute(write('sheet-2', [[0, 3, '=@Source!A1:A3']]))).status).toBe('committed');
    const current = runtime.snapshot().document();
    // 8279056c's reproduced eager-read result: Source A2 and Report D1
    // falsely show CYCLE. Preserve that baseline stamp as an input, not an oracle.
    const baseline: typeof current = {...current, results: {...current.results,
      evaluation: {...current.results.evaluation, calculationSemantics: 3},
      cells: {...current.results.cells,
        'sheet-1': current.results.cells['sheet-1'].map(cell => cell.row === 1 && cell.col === 0 ? {...cell, data: {value: {kind: 'error', type: ErrorType.CYCLE}}} : cell),
        'sheet-2': [{row: 0, col: 3, data: {value: {kind: 'error', type: ErrorType.CYCLE}}}],
      }}};
    expect(loadWorkbookRuntime(baseline, options, () => {})).toMatchObject({status: 'rejected',
      message: 'Saved results disagree with recalculation: 2 cell result(s).'});
    const corrected = loadWorkbookRuntime(baseline, {...options, resultAgreement: 'recompute'}, () => {});
    expect(corrected.status).toBe('loaded'); if (corrected.status !== 'loaded') throw Error(corrected.message);
    try {
      expect(corrected.report).toEqual({changedCells: 2, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
        resourceErrors: 0, semanticsChanged: true, savedSemantics: 3, samples: [
          {sheetId: 'sheet-1', row: 1, col: 0, reason: 'changed'}, {sheetId: 'sheet-2', row: 0, col: 3, reason: 'changed'},
        ]});
      expect(corrected.runtime.snapshot().document()).toEqual(current);
      expect(corrected.runtime.snapshot().cell('sheet-2', {row: 0, col: 3})).toMatchObject({input: '=@Source!A1:A3', value: n(10)});
      const fresh = loadWorkbookRuntime(corrected.runtime.snapshot().document(), options, () => {});
      expect(fresh.status).toBe('loaded'); if (fresh.status !== 'loaded') throw Error(fresh.message);
      try {
        expect(fresh.report).toMatchObject({semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION, changedCells: 0});
        expect(fresh.runtime.snapshot().document()).toEqual(current);
      } finally {fresh.runtime.dispose();}
    } finally {corrected.runtime.dispose();}
  } finally {runtime.dispose();}
});

// Excel 16.114, 2026-10-20: Source A2 refers back to Report D1, but only
// Source A1 is consumed. IF/LET/LAMBDA reference compositions also yield 10.
it.each(['=@Source!A1:A3', '=@IF(Source!C1,Source!A1:A3,Source!B1:B3)',
  '=@LET(x,Source!A1:A3,x)', '=LET(x,Source!A1:A3,@x)',
  '=@LAMBDA(x,x)(Source!A1:A3)', '=LAMBDA(x,@x)(Source!A1:A3)',
  '=@Values', '=@ValueFormula', '=@(Source!A1):Source!A3'])('avoids unselected feedback cycles through %s', async formula => {
  for (const reverse of [false, true]) {
    const runtime = createWorkbookRuntime(options, () => {});
    const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result.status).toBe('committed'); return result;};
    const values = () => [runtime.snapshot().cell('sheet-1', {row: 1, col: 0})?.value, runtime.snapshot().cell('sheet-2', {row: 0, col: 3})?.value];
    const consistent = () => {
      const doc = runtime.snapshot().document(), loaded = loadWorkbookRuntime(doc, options, () => {});
      expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
      expect(loaded.runtime.snapshot().document()).toEqual(doc); loaded.runtime.dispose();
    };
    try {
      await commit({kind: 'sheet.rename', sheetId: 'sheet-1', name: 'Source'}); await commit({kind: 'sheet.create', name: 'Report'});
      await commit({kind: 'name.setRange', name: 'Values', sheetId: 'sheet-1', start: {row: 0, col: 0}, end: {row: 2, col: 0}});
      await commit({kind: 'name.setFormula', name: 'ValueFormula', sheetId: 'sheet-1', baseCell: {row: 0, col: 0}, refersTo: '=IF(TRUE,Source!$A$1:$A$3,0)'});
      const source = write('sheet-1', [[0, 0, '10'], [1, 0, '=Report!D1'], [2, 0, '30'], [0, 1, '7'], [1, 1, '8'], [2, 1, '9'], [0, 2, 'TRUE']]);
      const report = write('sheet-2', [[0, 3, formula]]);
      for (const command of reverse ? [report, source] : [source, report]) await commit(command);
      expect(values()).toEqual([n(10), n(10)]); consistent();
      const before = runtime.snapshot().document(), changed = await commit(write('sheet-1', [[0, 0, '40']]));
      expect(values()).toEqual([n(40), n(40)]); consistent();
      if (changed.status !== 'committed') throw Error('Expected commit');
      const after = runtime.snapshot().document();
      expect((await runtime.restore(changed.commit.history, 'undo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(changed.commit.history, 'redo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(after);
      await commit(write('sheet-1', [[2, 0, '=A3']]));
      expect(runtime.snapshot().cell('sheet-1', {row: 2, col: 0})?.value).toEqual(e('#CYCLE!'));
      expect(values()).toEqual([n(40), n(40)]); consistent();
    } finally {runtime.dispose();}
  }
});
it('keeps mixed LET/LAMBDA consumers reusable and actual array computations whole', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute(write('sheet-1', [[0, 0, '10'], [1, 0, '20'], [2, 0, '30'],
      [1, 3, '=LET(x,A1:A3,@x+SUM(x))'], [1, 4, '=LET(x,A1:A3,SUM(x)+@x)'],
      [1, 5, '=@LET(x,A1:A3,x+0)'], [1, 6, '=@LAMBDA(x,x+0)(A1:A3)'],
      [1, 7, '=LAMBDA(x,@x+SUM(x))(A1:A3)'], [1, 8, '=@IF(TRUE,A1:A3,0)'],
      [1, 9, '=@IF(TRUE,A1:A3+0,0)']]))).status).toBe('committed');
    expect([3, 4, 5, 6, 7, 8, 9].map(col => runtime.snapshot().cell('sheet-1', {row: 1, col})?.value))
      .toEqual([n(80), n(80), n(10), n(10), n(80), n(20), n(10)]);
  } finally {runtime.dispose();}
});
it('reads no values for geometry-only consumers, but true value cycles still fail and recover', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute(write('sheet-1', [[0, 0, '=ROW(@A1:A3)'], [0, 1, '=ISREF(@B1:B3)'],
      [0, 3, '=@D1'], [0, 4, '=@F1'], [0, 5, '=@E1']]))).status).toBe('committed');
    expect([0, 1, 3, 4, 5].map(col => runtime.snapshot().cell('sheet-1', {row: 0, col})?.value))
      .toEqual([n(1), true, e('#CYCLE!'), e('#CYCLE!'), e('#CYCLE!')]);
    expect((await runtime.execute(write('sheet-1', [[0, 3, '9'], [0, 4, '7']]))).status).toBe('committed');
    expect(runtime.snapshot().cell('sheet-1', {row: 0, col: 5})?.value).toEqual(n(7));
    expect((await runtime.execute(write('sheet-1', [[0, 3, '=SUM(D1:D3)']]))).status).toBe('committed');
    expect(runtime.snapshot().cell('sheet-1', {row: 0, col: 3})?.value).toEqual(e('#CYCLE!'));
  } finally {runtime.dispose();}
});

it('retains branch, selected-value and name-definition dependencies without reading the other branch', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {expect((await runtime.execute(command)).status).toBe('committed');};
  const result = () => runtime.snapshot().cell('sheet-2', {row: 0, col: 3})?.value;
  try {
    await commit({kind: 'sheet.rename', sheetId: 'sheet-1', name: 'Source'});
    await commit({kind: 'sheet.create', name: 'Report'});
    await commit({kind: 'name.setFormula', name: 'Choice', sheetId: 'sheet-1', baseCell: {row: 0, col: 0},
      refersTo: '=IF(Source!$C$1,Source!$A$1:$A$3,Source!$B$1:$B$3)'});
    await commit(write('sheet-1', [[0, 0, '10'], [1, 0, '=Report!D1'], [0, 1, '7'], [0, 2, 'TRUE']]));
    await commit(write('sheet-2', [[0, 3, '=@Choice']])); expect(result()).toEqual(n(10));
    await commit(write('sheet-1', [[0, 2, 'FALSE']])); expect(result()).toEqual(n(7));
    await commit(write('sheet-1', [[0, 0, '17']])); expect(result()).toEqual(n(7));
    await commit(write('sheet-1', [[0, 1, '8']])); expect(result()).toEqual(n(8));
    await commit({kind: 'name.setRange', name: 'Choice', sheetId: 'sheet-1', start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    expect(result()).toEqual(n(17));
    await commit(write('sheet-2', [[0, 3, '=@(Source!A1:A3+0)']])); expect(result()).toEqual(e('#CYCLE!'));
    await commit(write('sheet-2', [[0, 3, '=@Choice']])); expect(result()).toEqual(n(17));
  } finally {runtime.dispose();}
});

it('meters selected references, materialization-only reads and actual arrays at their consumption boundary', async () => {
  const runtime = createWorkbookRuntime({...options, calculationLimits: {maxCellReads: 1, maxArrayCells: 1}}, () => {});
  const input = async (formula: string) => {
    expect((await runtime.execute(write('sheet-1', [[0, 3, formula]]))).status).toBe('committed');
    return runtime.snapshot().cell('sheet-1', {row: 0, col: 3})?.value;
  };
  try {
    expect((await runtime.execute(write('sheet-1', [[0, 0, '9']]))).status).toBe('committed');
    expect(await input('=@A1:A1048576')).toEqual(n(9));
    expect(await input('=LET(x,A1:A2,x)')).toEqual(e('#CALC!'));
    expect(await input('=@(A1:A2+0)')).toEqual(e('#CALC!'));
    expect(await input('=@SEQUENCE(2)')).toEqual(e('#CALC!'));
    expect(await input('=LAMBDA(x,@x)(A1:A1048576)')).toEqual(n(9));
    expect(await input('=LAMBDA(x,x)(B1)')).toEqual(n(0));
    expect(await input('=LAMBDA(x,ISBLANK(x))(B1)')).toBe(true);
  } finally {runtime.dispose();}
});

it('retains live spill shape and anchor computation dependencies through deferred compositions', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {expect((await runtime.execute(command)).status).toBe('committed');};
  const results = () => [3, 4, 5, 6].map(col => runtime.snapshot().cell('sheet-2', {row: 1, col})?.value);
  try {
    await commit({kind: 'sheet.create', name: 'Report'});
    await commit({kind: 'name.setFormula', name: 'Live', sheetId: 'sheet-1', baseCell: {row: 1, col: 0}, refersTo: '=Sheet1!$A$1#'});
    await commit(write('sheet-1', [[0, 2, '3'], [0, 0, '=SEQUENCE(C1,1,10)']]));
    await commit(write('sheet-2', [[1, 3, '=@Live'], [1, 4, '=@IF(TRUE,Sheet1!A1#,0)'],
      [1, 5, '=LET(x,Sheet1!A1#,@x)'], [1, 6, '=LAMBDA(x,@x)(Sheet1!A1#)']]));
    expect(results()).toEqual([n(11), n(11), n(11), n(11)]);
    await commit(write('sheet-1', [[0, 2, '1']])); expect(results()).toEqual([n(10), n(10), n(10), n(10)]);
    await commit(write('sheet-1', [[2, 0, 'blocked'], [0, 2, '3']])); expect(results()).toEqual(Array(4).fill(e('#SPILL!')));
    await commit(write('sheet-1', [[2, 0, '']])); expect(results()).toEqual([n(11), n(11), n(11), n(11)]);
    // The anchor must actually compute to establish a live spill. @ cannot
    // discard a dependency used to compute its array, even with equal first value.
    await commit(write('sheet-1', [[0, 0, '=SEQUENCE(3,1,10+Report!D2*0)']]));
    expect(results()).toEqual(Array(4).fill(e('#CYCLE!')));
    await commit(write('sheet-1', [[0, 0, '=SEQUENCE(C1,1,10)']])); expect(results()).toEqual([n(11), n(11), n(11), n(11)]);
  } finally {runtime.dispose();}
});
