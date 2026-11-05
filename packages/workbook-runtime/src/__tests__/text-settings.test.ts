import {expect, it} from 'vitest';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {createWorkbookRuntime} from '../index';

it('recalculates TEXT and publishes its lifted spill when workbook separators change', async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    settings: {locale: 'en-US', decimalSeparator: '.', thousandsSeparator: ','}}, () => {});
  const sheetId = 'sheet-1';
  const values = (snapshot: ReturnType<typeof runtime.snapshot>) => [0, 1, 2].map(row =>
    snapshot.cell(sheetId, {row, col: 1})?.value);
  try {
    expect(await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {row: 0, col: 0, input: '1234.5'}, {row: 1, col: 0, input: '2.6'},
      {row: 2, col: 0, input: 'oops'}, {row: 0, col: 1, input: '=TEXT(A1:A3,"0,00")'},
    ]})).toMatchObject({status: 'committed'});
    const before = runtime.snapshot();
    expect(values(before)).toEqual(['1,235', '003', 'oops']);
    expect(await runtime.execute({kind: 'workbook.setSettings', settings: {
      decimalSeparator: ',', thousandsSeparator: '.',
    }})).toMatchObject({status: 'committed'});
    const after = runtime.snapshot();
    expect(after.settings).toMatchObject({locale: 'en-US', decimalSeparator: ',', thousandsSeparator: '.'});
    expect(after.cell(sheetId, {row: 0, col: 1})?.spill).toEqual({kind: 'anchor', width: 1, height: 3});
    expect(values(after)).toEqual(['1234,50', '2,60', 'oops']);
    expect(after.cell(sheetId, {row: 3, col: 1})?.value).toBeUndefined();
    expect(values(before)).toEqual(['1,235', '003', 'oops']);
  } finally {runtime.dispose();}
});
