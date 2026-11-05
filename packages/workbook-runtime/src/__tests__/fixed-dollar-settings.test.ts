import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";

it('recalculates FIXED/DOLLAR when workbook separators and currency change', async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    settings: {locale: 'en-US', decimalSeparator: '.', thousandsSeparator: ',', currencySymbol: '$'}}, () => {});
  const sheetId = 'sheet-1';
  const values = (snapshot: ReturnType<typeof runtime.snapshot>) => [0, 1, 2].map(row => snapshot.cell(sheetId, {row, col: 0})?.value);
  try {
    expect(await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {row: 0, col: 0, input: '=FIXED(1234.5)'},
      {row: 1, col: 0, input: '=DOLLAR(-2360.87)'},
      {row: 2, col: 0, input: '=LEN(FIXED(1E+190,0))'},
    ]})).toMatchObject({status: 'committed'});
    const before = runtime.snapshot();
    expect(values(before)).toEqual(['1,234.50', '($2,360.87)', {kind: 'number', value: 254}]);
    expect(await runtime.execute({kind: 'workbook.setSettings', settings: {
      locale: 'fr-FR', decimalSeparator: ',', thousandsSeparator: '.', dateOrderPreference: 'dmy', currencySymbol: 'MAD',
    }})).toMatchObject({status: 'committed'});
    const after = runtime.snapshot();
    expect(after.settings).toMatchObject({locale: 'fr-FR', decimalSeparator: ',', thousandsSeparator: '.', currencySymbol: 'MAD'});
    expect(values(after)).toEqual(['1.234,50', '(MAD2.360,87)', {kind: 'number', value: 254}]);
    expect(values(before)).toEqual(['1,234.50', '($2,360.87)', {kind: 'number', value: 254}]);
  } finally {runtime.dispose();}
});
