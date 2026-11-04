import {expect, it} from 'vitest';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from '../index';

// Excel 16.114 formula2, full rebuild and saved XML probes, 2026-10-20.
const options = {rows: 30, cols: 25, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const at = (address: string) => ({row: Number(address.slice(1)) - 1, col: address.charCodeAt(0) - 65});
const write = (cells: Record<string, string>, sheetId = 'sheet-1'): WorkbookCommand => ({kind: 'cells.write', sheetId,
  writes: Object.entries(cells).map(([address, input]) => ({...at(address), input}))});
const number = (value: number) => ({kind: 'number', value});
const error = (type: string) => ({kind: 'error', type});

it('intersects reference geometry, preserving identity, blanks, errors and value-array distinctions', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {expect((await runtime.execute(command)).status).toBe('committed');};
  const cell = (address: string, sheetId = 'sheet-1') => runtime.snapshot().cell(sheetId, at(address))?.value ?? null;
  try {
    await commit(write({A1: '11', A2: '22', A3: '33', B1: '=1/0', B3: '34', A5: '51', B5: '52', C5: '53',
      D2: '=@A1:A3', D4: '=@A1:A3', B8: '=@A5:C5', D8: '=@A5:C5', E2: '=@SEQUENCE(3,2,10)',
      F2: '=@{10,20;30,40}', G2: '=@(A1:A3+0)', H2: '=@IF(TRUE,A1:A3,0)', I2: '=@IF({TRUE;TRUE;TRUE},A1:A3,0)',
      J2: '=@LET(x,A1:A3,x)', K2: '=@LAMBDA(x,x)(A1:A3)', L2: '=ROW(@A1:A3)', M2: '=ISREF(@A1:A3)',
      N2: '=ISREF(@SEQUENCE(2))', O2: '=@B1:B3', P2: '=COUNTBLANK(@B1:B3)', Q2: '=ISBLANK(@B1:B3)',
      R2: '=COUNT(@B1:B3)', S2: '=@(A1,A3)', T2: '=@-A1:A3%', U2: '=@A1:A3%', V2: '=-@A1:A3',
      W2: '=@7', X2: '=@"x"', Y2: '=@(1/0)', D3: '=@A1', E3: '=@B1', F3: '=@B2', G3: '=ISREF(@A1)',
      H3: '=ROW(@SEQUENCE(2))', I3: '=@@A1:A3', J3: '=@A1:A3^2', K3: '=@A1:A3+1'}));
    expect(['D2', 'D4', 'B8', 'D8', 'E2', 'F2', 'G2', 'H2', 'I2', 'J2', 'K2', 'L2', 'M2', 'N2', 'O2', 'P2', 'Q2', 'R2', 'S2', 'T2', 'U2', 'V2', 'W2', 'X2', 'Y2'].map(a => cell(a)))
      .toEqual([number(22), error('#VALUE!'), number(52), error('#VALUE!'), number(10), number(10), number(11), number(22), number(11), number(22), number(22), number(2), true, false, number(0), number(1), true, number(0), error('#VALUE!'), number(-0.11), number(0.22), number(-22), number(7), 'x', error('#DIV/0!')]);
    expect(['D3', 'E3', 'F3', 'G3', 'H3', 'I3', 'J3', 'K3'].map(a => cell(a))).toEqual([number(11), error('#DIV/0!'), number(0), true, error('#VALUE!'), number(33), number(1089), number(34)]);
    await commit({kind: 'sheet.create', name: 'Report'});
    await commit(write({A2: '=@Sheet1!A1:B3', B2: '=@Sheet1!A1:B3', C2: '=@Sheet1!A1:B3', A5: '=@Sheet1!A1:B3',
      D2: '=SUM((@Sheet1!A1:A3):Sheet1!B3)'}, 'sheet-2'));
    expect(['A2', 'B2', 'C2', 'A5', 'D2'].map(a => cell(a, 'sheet-2'))).toEqual([number(22), number(0), error('#VALUE!'), error('#VALUE!'), number(89)]);
  } finally {runtime.dispose();}
});

it.each([false, true])('updates shape and obstruction recovery with unchanged anchor, reverse=%s', async reverse => {
  const runtime = createWorkbookRuntime(options, () => {});
  const cell = (a: string) => runtime.snapshot().cell('sheet-1', at(a))?.value ?? null;
  const commit = async (cells: Record<string, string>) => {const outcome = await runtime.execute(write(cells)); expect(outcome.status).toBe('committed'); return outcome;};
  const consistent = () => {
    const doc = runtime.snapshot().document(), loaded = loadWorkbookRuntime(doc, options, () => {});
    expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(doc); loaded.runtime.dispose();
  };
  const check = (values: unknown[]) => {expect(['D2', 'D3', 'E2', 'F2', 'G2', 'H2', 'I2'].map(cell)).toEqual(values); consistent();};
  try {
    const source = {C1: '3', A1: '=SEQUENCE(C1,1,10)'}, report = {D2: '=@A1#', D3: '=@A1#', E2: '=@SEQUENCE(C1,1,10)', F2: '=@A1',
      G2: '=@FILTER(A1#,A1#>0)', H2: '=@LET(x,IF(TRUE,A1#,0),x)', I2: '=@LAMBDA(x,x)(A1#)'};
    for (const cells of reverse ? [report, source] : [source, report]) await commit(cells);
    check([number(11), number(12), number(10), number(10), number(10), number(11), number(11)]);
    await commit({C1: '1'}); check(Array.from({length: 7}, () => number(10)));
    await commit({A3: 'blocked', C1: '3'});
    check([error('#SPILL!'), error('#SPILL!'), number(10), error('#SPILL!'), error('#SPILL!'), error('#SPILL!'), error('#SPILL!')]);
    const before = runtime.snapshot().document(), fixed = await commit({A3: ''});
    check([number(11), number(12), number(10), number(10), number(10), number(11), number(11)]);
    const after = runtime.snapshot().document(); if (fixed.status !== 'committed') throw Error('Expected commit');
    expect((await runtime.restore(fixed.commit.history, 'undo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(fixed.commit.history, 'redo')).status).toBe('committed'); expect(runtime.snapshot().document()).toEqual(after);
    await commit({A1: '10'}); expect(cell('D2')).toEqual(error('#REF!'));
    await commit({A1: '=SEQUENCE(C1,1,10)'}); expect(cell('D2')).toEqual(number(11)); consistent();
  } finally {runtime.dispose();}
});

it('keeps true selected cycles recoverable and charges only consumed reference cells', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute(write({A1: '=@A1', D1: '=@SEQUENCE(2)'}))).status).toBe('committed');
    expect(runtime.snapshot().cell('sheet-1', at('A1'))?.value).toEqual(error('#CYCLE!'));
    expect((await runtime.execute(write({A1: '7', D1: '=@A1'}))).status).toBe('committed');
    expect(runtime.snapshot().cell('sheet-1', at('D1'))?.value).toEqual(number(7));
  } finally {runtime.dispose();}
  const limited = createWorkbookRuntime({...options, calculationLimits: {maxCellReads: 5}}, () => {});
  try {
    expect((await limited.execute(write({A1: '7', D1: '=IFERROR(@A1:A10,99)'}))).status).toBe('committed');
    expect(limited.snapshot().cell('sheet-1', at('D1'))?.value).toEqual(number(7));
    // Actual value arrays and aggregates still consume the whole reference.
    for (const input of ['=@(A1:A10+0)', '=SUM(A1:A10)']) {
      expect((await limited.execute(write({D1: input}))).status).toBe('committed');
      expect(limited.snapshot().cell('sheet-1', at('D1'))?.value).toEqual(error('#CALC!'));
    }
    expect((await limited.execute(write({D1: '=@A1:A2'}))).status).toBe('committed');
    expect(limited.snapshot().cell('sheet-1', at('D1'))?.value).toEqual(number(7));
  } finally {limited.dispose();}
});

// Existing IF shape policy; @ does not broaden array broadcasting. Excel yields 11.
// TODO existing IF lifting: @IF({TRUE},A1:A3,0), A1:A3 = 11;22;33,
// must yield 11 at D2. Do not assert the current #VALUE! as a correct result.

it('uses candidate validation coordinates and rolls back the entire rejected batch', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute(write({B1: '10', B2: '20'}))).status).toBe('committed');
    expect((await runtime.execute({kind: 'dataValidation.create', sheetId: 'sheet-1', definition: {
      ranges: [{start: at('A1'), end: at('A2')}], allowBlank: false, invalidBehavior: 'reject',
      condition: {kind: 'number', mode: 'decimal', operator: 'equal', operand: {kind: 'formula', formula: '=@$B$1:$B$2'}, formulaAnchor: at('A1')},
    }})).status).toBe('committed');
    expect((await runtime.execute(write({A1: '10', A2: '20'}))).status).toBe('committed');
    const before = runtime.snapshot().document();
    expect(await runtime.execute(write({A1: '10', A2: '10'}))).toMatchObject({status: 'rejected', code: 'dataValidation'});
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.execute(write({B2: '30', A2: '30'}))).status).toBe('committed');
    expect(runtime.snapshot().cell('sheet-1', at('A2'))?.value).toEqual(number(30));
  } finally {runtime.dispose();}
});

it('uses singleton references as scalar operator conditions while preserving reference consumers', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: 'name.setRange', name: 'Rate', sheetId: 'sheet-1', start: at('A3'), end: at('A3')})).status).toBe('committed');
    expect((await runtime.execute(write({A1: '1.4', A2: '2.4', A3: '3.4', A4: '4.4', A5: '5.4',
      D3: '=MAX(IF(A3>2,A1:A5))', E3: '=MAX(IF(@(A1:A5),A1:A5))',
      F3: '=MAX(IF(@(A1:A5)>2,A1:A5))', G3: '=SUM(IF(@(A1:A5)>2,A1:A5))',
      H3: '=MAX(IF(A3:A3>2,A1:A5))', I3: '=SUM(IF(INDEX(A1:A5,3)>2,A1:A5))',
      J3: '=SUM(IF(Rate>2,A1:A5))', K3: '=ROW(@A1:A5)', L3: '=ROWS(@A1:A5)', M3: '=ISREF(@A1:A5)',
      N3: '=SEQUENCE(1,1,3.4)', O3: '=SUM(IF(N3#>2,A1:A5))'}))).status).toBe('committed');
    expect(['D3', 'E3', 'F3', 'G3', 'H3', 'I3', 'J3', 'K3', 'L3', 'M3', 'N3', 'O3']
      .map(address => runtime.snapshot().cell('sheet-1', at(address))?.value)).toEqual([
      number(5.4), number(5.4), number(5.4), number(17), number(5.4), number(17), number(17),
      number(3), number(1), true, number(3.4), number(17),
    ]);
  } finally {runtime.dispose();}
});

it('preserves direct-cell and singleton-range left errors over a self-referencing right operand', async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute(write({A1: '=#N/A',
      B1: '=A1+B1', C1: '=A1:A1+C1', D1: '=A1&D1', E1: '=A1:A1&E1',
      F1: '=A1=F1', G1: '=A1:A1=G1'}))).status).toBe('committed');
    expect(['B1', 'C1', 'D1', 'E1', 'F1', 'G1'].map(address => runtime.snapshot().cell('sheet-1', at(address))?.value))
      .toEqual([error('#N/A'), error('#N/A'), error('#N/A'), error('#N/A'), error('#N/A'), error('#N/A')]);
  } finally {runtime.dispose();}
});
