import {expect, it} from 'vitest';
import {readXlsx, writeXlsx, type XlsxWorkbook} from '@msheet/xlsx';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {RuntimeWorkbookXlsxAdapter} from '../runtime';
import {lowerLegacyCellFormula} from '../runtime-xlsx-legacy-formulas';

// Excel 16.114.1, 2026-11-04: legacy entry at row 3; A1:A5 numeric,
// B1:B5 text. Expected syntax uses msheet's existing grouped @ spelling.
const excelCases = [
  ['=ROUND(A1:A5,0)', '=ROUND(@(A1:A5),0)', 3],
  ['=ROUNDDOWN(A1:A5,0)', '=ROUNDDOWN(@(A1:A5),0)', 3],
  ['=FIXED(A1:A5,1)', '=FIXED(@(A1:A5),1)', '3.4'],
  ['=CONCATENATE(B1:B5,"x")', '=CONCATENATE(@(B1:B5),"x")', 'efx'],
  ['=CONCATENATE(A1:A5)', '=CONCATENATE(@(A1:A5))', '3.4'],
  ['=MID(B1:B5,1,1)', '=MID(@(B1:B5),1,1)', 'e'],
  ['=YEAR(A1:A5)', '=YEAR(@(A1:A5))', 1900],
  ['=MONTH(A1:A5)', '=MONTH(@(A1:A5))', 1],
  ['=DAY(A1:A5)', '=DAY(@(A1:A5))', 3],
  ['=SUMIF(A1:A5,">2",A1:A5)', '=SUMIF(A1:A5,">2",A1:A5)', 15.6],
  ['=SUMIF(A1:A5,A1:A5)', '=SUMIF(A1:A5,@(A1:A5))', 3.4],
  ['=SUMIF(A1:A5,">"&A1:A5,A1:A5)', '=SUMIF(A1:A5,">"&@(A1:A5),A1:A5)', 9.8],
  ['=MAX(A1:A5)', '=MAX(A1:A5)', 5.4],
  ['=MAX(A1:A5,A3)', '=MAX(A1:A5,A3)', 5.4],
  ['=IF(A1:A5>2,1,0)', '=IF(@(A1:A5)>2,1,0)', 1],
  ['=IF(A3>2,A1:A5,0)', '=@(IF(A3>2,A1:A5,0))', 3.4],
  ['=IF(A3,A1:A5)', '=@(IF(A3,A1:A5))', 3.4],
  ['=ROUND(SUM(A1:A5),0)', '=ROUND(SUM(A1:A5),0)', 17],
  ['=SUM(ROUND(A1:A5,0))', '=SUM(ROUND(@(A1:A5),0))', 3],
  ['=MAX(ROUND(A1:A5,0))', '=MAX(ROUND(@(A1:A5),0))', 3],
  ['=ROUND(A1:A5*2,0)', '=ROUND(@(A1:A5)*2,0)', 7],
  ['=CONCATENATE(ROUND(A1:A5,0),"")', '=CONCATENATE(ROUND(@(A1:A5),0),"")', '3'],
  ['=FIXED(SUM(A1:A5))', '=FIXED(SUM(A1:A5))', '17.00'],
  ['=ROUND(A3,0)+A1:A5', '=ROUND(A3,0)+@(A1:A5)', 6.4],
  ['=SUM(IF(A1:A5>2,1,0))', '=SUM(IF(@(A1:A5)>2,1,0))', 1],
  ['=MAX(IF(A1:A5>2,A1:A5))', '=MAX(IF(@(A1:A5)>2,A1:A5))', 5.4],
  ['=ROUNDDOWN(SUMIF(A1:A5,">0"),0)', '=ROUNDDOWN(SUMIF(A1:A5,">0"),0)', 17],
  ['=MID(CONCATENATE(B1:B5),1,1)', '=MID(CONCATENATE(@(B1:B5)),1,1)', 'e'],
  ['=SUMIF(A:A,">2",A:A)', '=SUMIF(A:A,">2",A:A)', 15.6],
  ['=ROUND(A:A,0)', '=ROUND(@(A:A),0)', 3],
] as const;

it.each(excelCases)('lowers common legacy Excel context %s', (source, expected) => {
  expect(lowerLegacyCellFormula(source)).toBe(expected);
});

it.each([
  '=SUM(IF({TRUE;FALSE;TRUE},A1:A3,0))', '=IF({TRUE},A1:A5)',
  '=SUM(ROUND({1.4;2.6},0))',
  '=SUM(SUMIF(A1:A5,{">2",">4"},A1:A5))',
  '=ROUND(A1:A5*{1;2},0)', '=SUM(IF(SEQUENCE(3)>1,1,0))',
  '=SUM(SQRT({1;4}))', '=SQRT({11;22;33})', '=SUM(ABS({-1;4}))',
  '=ROUND(SEQUENCE(3),0)', '=ROUND(ROW(A1:A5),0)',
  '=ROUND(-ROW(A1:A5),0)', '=ROUND(ROW(A1:A5)%,0)',
  '=ROUND(ROW(A1:A5)+1,0)', '=ROUND(A1:A5+SEQUENCE(3),0)',
  '=ROUND(A1:A5,-{1;2})', '=FIXED(A1:A5,1,{TRUE;FALSE})',
  '=CONCATENATE("x",SEQUENCE(3))', '=MID(B1:B5,SEQUENCE(3),1)',
  '=YEAR({1;2})', '=MONTH(ROW(A1:A5))', '=DAY(SEQUENCE(3))',
  '=SUM(IF(ROW(A1:A5)>1,1,0))', '=SUMIF(A1:A5,ROW(A1:A5))',
])('rejects the entire formula when a scalar slot contains an array: %s', source => {
  expect(lowerLegacyCellFormula(source)).toBeNull();
});

it.each([
  ['ROUND', 2, 2], ['ROUNDDOWN', 2, 2], ['FIXED', 1, 3],
  ['CONCATENATE', 1, 255], ['MID', 3, 3], ['YEAR', 1, 1],
  ['MONTH', 1, 1], ['DAY', 1, 1], ['SUMIF', 2, 3],
] as const)('enforces the verified argument bounds for %s', (name, min, max) => {
  const formula = (count: number) => `=${name}(${Array(count).fill('A1').join(',')})`;
  expect(lowerLegacyCellFormula(formula(min))).toBe(formula(min));
  expect(lowerLegacyCellFormula(formula(max))).toBe(formula(max));
  expect(lowerLegacyCellFormula(formula(min - 1))).toBeNull();
  expect(lowerLegacyCellFormula(formula(max + 1))).toBeNull();
});

it.each([
  ['=ROUND(A1)', null], ['=SUMIF(A1:A5)', null], ['=MID(B1,1)', null],
  ['=SUM(IF(A1:A5,A1:A5))', '=SUM(IF(@(A1:A5),A1:A5))'],
  ['=IF(A1:A5>0,A1:A5,0)', '=@(IF(@(A1:A5)>0,A1:A5,0))'],
  ['=ROUND(A1:A5,A1:A5)', '=ROUND(@(A1:A5),@(A1:A5))'],
  ['=FIXED(A1:A5,A1:A5,A1:A5)', '=FIXED(@(A1:A5),@(A1:A5),@(A1:A5))'],
  ['=MID(B1:B5,A1:A5,A1:A5)', '=MID(@(B1:B5),@(A1:A5),@(A1:A5))'],
  ['=SUM(ROUND(@SEQUENCE(3),0))', '=SUM(ROUND(@SEQUENCE(3),0))'],
  ['=SUMPRODUCT(ROUND({1.4;2.6},0))', '=SUMPRODUCT(ROUND({1.4;2.6},0))'],
  ['=MAX(LEN("x"),ROUND(A1:A5,0))', null],
])('retains bounded scalar-slot and explicit-array semantics: %s', (source, expected) => {
  expect(lowerLegacyCellFormula(source)).toBe(expected);
});

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const sheetDefaults = {visibility: 'visible', showGridlines: true, frozenRows: 0, frozenColumns: 0,
  merges: [], columns: [], rows: []} as const;

it.each(['{1;2}', 'SEQUENCE(3)', 'ROW(A1:A5)', '{1;2}+1', 'SEQUENCE(3)*2', 'ROW(A1:A5)-1'])(
  'rejects array-shaped INDEX selectors in every scalar slot: %s', selector => {
    expect(lowerLegacyCellFormula(`=ROUND(INDEX(A1:A5,${selector}),0)`)).toBeNull();
    expect(lowerLegacyCellFormula(`=SUMIF(A1:A5,INDEX(A1:A5,${selector}))`)).toBeNull();
    expect(lowerLegacyCellFormula(`=IF(INDEX(A1:A5,${selector}),1,0)`)).toBeNull();
    expect(lowerLegacyCellFormula(`=ROUND(INDEX(A1:E5,1,${selector}),0)`)).toBeNull();
    expect(lowerLegacyCellFormula(`=SUMIF(A1:A5,INDEX(A1:E5,1,${selector}))`)).toBeNull();
    expect(lowerLegacyCellFormula(`=IF(INDEX(A1:E5,1,${selector}),1,0)`)).toBeNull();
  });

it('retains an array-selector INDEX formula and its unsupported-content diagnostic on import', async () => {
  const input = await writeXlsx({dateSystem: '1900', calculationMode: 'automatic', fullCalculationOnLoad: true,
    styles: [{}], sheets: [{...sheetDefaults, name: 'Unverified', cells: [
      ...[1.4, 2.4, 3.4, 4.4, 5.4].map((value, row) => ({row, col: 0, value: {kind: 'number' as const, value}})),
      {row: 2, col: 5, formula: {kind: 'ordinary', expression: 'ROUND(INDEX(A1:A5,{1;2}),0)'}, value: {kind: 'error', value: '#VALUE!'}},
    ]}]});
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(input);
  expect(imported.diagnostics.filter(item => item.code === 'unsupported-content')).toEqual([{
    severity: 'warning', code: 'unsupported-content', sheetName: 'Unverified',
    message: '1 legacy cell formula(s) use unverified implicit-intersection contexts (for example F3); formulas were retained unchanged and may calculate differently.',
  }]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 2, col: 5})?.input).toBe('=ROUND(INDEX(A1:A5,{1;2}),0)');
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 2, col: 5})?.value).toEqual({kind: 'error', type: '#VALUE!'});
  } finally {loaded.runtime.dispose();}
});

it('imports common legacy formulas with Excel values, row intersection and zero unsupported warnings', async () => {
  const cells: XlsxWorkbook['sheets'][number]['cells'][number][] = [
    ...[1.4, 2.4, 3.4, 4.4, 5.4].map((value, row) => ({row, col: 0, value: {kind: 'number' as const, value}})),
    ...['ab', 'cd', 'ef', 'gh', 'ij'].map((value, row) => ({row, col: 1, value: {kind: 'string' as const, value}})),
    // Computed date arithmetic (not Excel-observed): 2023-01-01 through 2023-05-01.
    ...[44927.5, 44958.5, 44986.5, 45017.5, 45047.5].map((value, row) => ({row, col: 2, value: {kind: 'number' as const, value}})),
    ...excelCases.map(([source, , observedValue], index) => {
      const dateCase = index >= 6 && index <= 8;
      const value = dateCase ? [2023, 3, 1][index - 6] : observedValue;
      return {row: 2, col: index + 5,
        formula: {kind: 'ordinary' as const, expression: (dateCase ? source.replace('A1:A5', 'C1:C5') : source).slice(1)},
        value: typeof value === 'number' ? {kind: 'number' as const, value} : {kind: 'string' as const, value}};
    }),
    {row: 0, col: 5, formula: {kind: 'ordinary', expression: 'ROUND(A1:A5,0)'}, value: {kind: 'number', value: 1}},
    {row: 3, col: 5, formula: {kind: 'ordinary', expression: 'CONCATENATE(B1:B5,"x")'}, value: {kind: 'string', value: 'ghx'}},
    {row: 5, col: 5, formula: {kind: 'ordinary', expression: 'MID(B1:B5,1,1)'}, value: {kind: 'error', value: '#VALUE!'}},
  ];
  const input = await writeXlsx({dateSystem: '1900', calculationMode: 'automatic', fullCalculationOnLoad: true,
    styles: [{}], sheets: [{...sheetDefaults, name: 'Legacy', cells}]});
  const raw = await readXlsx(input);
  expect(raw.workbook.sheets).toHaveLength(1);
  expect(raw.workbook.sheets[0].cells.filter(cell => cell.formula)).toHaveLength(33);
  expect(raw.workbook.sheets[0].cells.filter(cell => cell.formula?.kind === 'ordinary')).toHaveLength(33);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(input);
  expect(imported.diagnostics.filter(item => item.code === 'unsupported-content')).toEqual([]);
  expect(imported.diagnostics.filter(item => item.code === 'formula-result')).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    const cell = (row: number, col: number) => loaded.runtime.snapshot().cell('sheet-1', {row, col});
    expect(excelCases.map((_, index) => cell(2, index + 5)?.input)).toEqual(excelCases.map(([, expected], index) => index >= 6 && index <= 8 ? expected.replace('A1:A5', 'C1:C5') : expected));
    expect(excelCases.map((_, index) => cell(2, index + 5)?.value)).toEqual([
      {kind: 'number', value: 3}, {kind: 'number', value: 3}, '3.4',
      'efx', '3.4', 'e',
      // Computed Gregorian date arithmetic, not Excel-observed values.
      {kind: 'number', value: 2023}, {kind: 'number', value: 3}, {kind: 'number', value: 1},
      {kind: 'number', value: 15.6}, {kind: 'number', value: 3.4}, {kind: 'number', value: 9.8},
      {kind: 'number', value: 5.4}, {kind: 'number', value: 5.4}, {kind: 'number', value: 1},
      {kind: 'number', value: 3.4}, {kind: 'number', value: 3.4}, {kind: 'number', value: 17},
      {kind: 'number', value: 3}, {kind: 'number', value: 3}, {kind: 'number', value: 7},
      '3', '17.00', {kind: 'number', value: 6.4},
      {kind: 'number', value: 1}, {kind: 'number', value: 5.4}, {kind: 'number', value: 17},
      'e', {kind: 'number', value: 15.6}, {kind: 'number', value: 3},
    ]);
    expect([cell(0, 5)?.input, cell(3, 5)?.input, cell(5, 5)?.input]).toEqual([
      '=ROUND(@(A1:A5),0)', '=CONCATENATE(@(B1:B5),"x")', '=MID(@(B1:B5),1,1)',
    ]);
    expect([cell(0, 5)?.value, cell(3, 5)?.value, cell(5, 5)?.value]).toEqual([
      {kind: 'number', value: 1}, 'ghx', {kind: 'error', type: '#VALUE!'},
    ]);
  } finally {loaded.runtime.dispose();}
});

it('intersects a horizontal legacy ROUND reference by column outside the data row', async () => {
  const input = await writeXlsx({dateSystem: '1900', calculationMode: 'automatic', fullCalculationOnLoad: true,
    styles: [{}], sheets: [{...sheetDefaults, name: 'Horizontal', cells: [
      ...[1.4, 2.4, 3.4, 4.4, 5.4].map((value, col) => ({row: 0, col, value: {kind: 'number' as const, value}})),
      {row: 2, col: 2, formula: {kind: 'ordinary', expression: 'ROUND(A1:E1,0)'}, value: {kind: 'number', value: 3}},
    ]}]});
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(input);
  expect(imported.diagnostics.filter(item => item.code === 'unsupported-content' || item.code === 'formula-result')).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe('loaded'); if (loaded.status !== 'loaded') throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 2, col: 2})?.input).toBe('=ROUND(@(A1:E1),0)');
    expect(loaded.runtime.snapshot().cell('sheet-1', {row: 2, col: 2})?.value).toEqual({kind: 'number', value: 3});
  } finally {loaded.runtime.dispose();}
});
