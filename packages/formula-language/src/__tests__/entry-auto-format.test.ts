import {describe, expect, it} from 'vitest';
import {createCellDataFromInput, parseInput} from '../cell-input';
import {formatCellDisplay} from '@msheet/formula/display-format';

const shapes = [
  ['1/2/2024', 'm/d/yy', 'date', 45293],
  ['1/2/24', 'm/d/yy', 'date', 45293],
  ['1-2-2024', 'm/d/yy', 'date', 45293],
  ['2024-01-02', 'm/d/yy', 'date', 45293],
  ['2-Jan-2024', 'd-mmm-yy', 'date', 45293],
  ['2-Jan-24', 'd-mmm-yy', 'date', 45293],
  ['13:30', 'h:mm', 'time', 0.5625],
  ['13:30:15', 'h:mm:ss', 'time', 0.5626736111111111],
  ['1:30 PM', 'h:mm AM/PM', 'time', 0.5625],
  ['1:30:15 pm', 'h:mm:ss AM/PM', 'time', 0.5626736111111111],
  ['1/2/2024 13:30', 'm/d/yy h:mm', 'date-time', 45293.5625],
  ['2-Jan-2024 1:30:15 PM', 'm/d/yy h:mm', 'date-time', 45293.56267361111],
] as const;
const dates = ['m/d/yy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'm/d/yy h:mm'];
// # ??/??, mm:ss, mm:ss.0 / ECMA's mmss.0 are inferred, unprobed.
const times = ['h:mm', 'h:mm AM/PM', 'h:mm:ss', 'h:mm:ss AM/PM', 'mm:ss', '[h]:mm:ss', 'mm:ss.0', 'mmss.0'];
const percents = ['0%', '0.00%'];
const otherReplaceable = ['0.00E+00', '# ?/?', '# ??/??'];
const inputs = [...shapes, ['50%', '0%', 'percent', 0.5], ['1.234%', '0.00%', 'percent', 0.01234]] as const;

// Literal oracle rows in the same input order as `inputs`; the held code is
// repeated only in the family slots that Excel keeps.
const matrixRows: [string, string[]][] = [
  ...dates.map(code => [code, [code, code, code, code, code, code, 'h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', code, code, '0%', '0.00%']] as [string, string[]]),
  ...times.map(code => [code, ['m/d/yy', 'm/d/yy', 'm/d/yy', 'm/d/yy', 'd-mmm-yy', 'd-mmm-yy', code, code, code, code, 'm/d/yy h:mm', 'm/d/yy h:mm', '0%', '0.00%']] as [string, string[]]),
  ...percents.map(code => [code, ['m/d/yy', 'm/d/yy', 'm/d/yy', 'm/d/yy', 'd-mmm-yy', 'd-mmm-yy', 'h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'm/d/yy h:mm', 'm/d/yy h:mm', code, code]] as [string, string[]]),
  ...otherReplaceable.map(code => [code, ['m/d/yy', 'm/d/yy', 'm/d/yy', 'm/d/yy', 'd-mmm-yy', 'd-mmm-yy', 'h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'm/d/yy h:mm', 'm/d/yy h:mm', '0%', '0.00%']] as [string, string[]]),
];

describe('Excel entry automatic formats', () => {
  it.each(['en-US', 'fr-FR'])('infers every accepted shape on General and displays literal oracles in %s', locale => {
    const displays = locale === 'en-US'
      ? ['1/2/2024', '1/2/2024', '1/2/2024', '1/2/2024', '2-Jan-24', '2-Jan-24', '13:30', '13:30:15', '1:30 PM', '1:30:15 PM', '1/2/2024 13:30', '1/2/2024 13:30']
      : ['02/01/2024', '02/01/2024', '02/01/2024', '02/01/2024', '2-Jan-24', '2-Jan-24', '13:30', '13:30:15', '1:30 PM', '1:30:15 PM', '02/01/2024 13:30', '02/01/2024 13:30'];
    for (const format of [undefined, {displayFormat: 'General'}]) {
      const cells = shapes.map(([input]) => createCellDataFromInput(input, {locale, dateOrderPreference: 'mdy', format}));
      expect(cells).toHaveLength(12);
      expect(cells.map(cell => cell.format)).toEqual(shapes.map(([, displayFormat]) => ({displayFormat})));
      expect(cells.map(cell => cell.value)).toEqual(shapes.map(([, , , value]) => ({kind: 'number', value})));
      expect(cells.map(cell => formatCellDisplay(cell, locale).text)).toEqual(displays);
    }
  });

  it.each(matrixRows)('implements replacement families for %s', (displayFormat, expected) => {
    const cells = inputs.map(([input]) => createCellDataFromInput(input, {locale: 'en-US', format: {displayFormat, bold: true}}));
    expect(cells).toHaveLength(14);
    expect(cells.map(cell => cell.format)).toEqual(expected.map(displayFormat => ({bold: true, displayFormat})));
  });

  // #,##0.00 is inferred, unprobed. Custom percent codes are deliberately sticky.
  it.each(['0', '0.00', '#,##0', '#,##0.00', '$#,##0.00', 'm/d/yyyy', 'yyyy-mm-dd', 'dd/mm/yyyy', '0.0%', '0.000%', 'H:MM', '0.00e+00'])('keeps nonreplaceable exact code %s', displayFormat => {
    const cells = inputs.map(([input]) => createCellDataFromInput(input, {locale: 'en-US', format: {displayFormat}}));
    expect(cells).toHaveLength(14);
    expect(cells.map(cell => cell.format)).toEqual(Array(14).fill({displayFormat}));
  });

  it.each(['en-US', 'fr-FR'])('publishes matrix display oracles in %s', locale => {
    const rows = [
      ['0.00', '1/2/2024', '0.00', '45293.00', '45293,00'],
      ['0.00', '13:30', '0.00', '0.56', '0,56'],
      ['0.00', '50%', '0.00', '0.50', '0,50'],
      ['h:mm', '1/2/2024', 'm/d/yy', '1/2/2024', '02/01/2024'],
      ['m/d/yy', '13:30', 'h:mm', '13:30', '13:30'],
      ['m/d/yy', '1/2/2024 13:30', 'm/d/yy', '1/2/2024', '02/01/2024'],
      ['d-mmm-yy', '1/2/2024 13:30', 'd-mmm-yy', '2-Jan-24', '2-Jan-24'],
      ['h:mm', '1:30 PM', 'h:mm', '13:30', '13:30'],
      ['0.00E+00', '50%', '0%', '50%', '50%'],
      ['0.00%', '50%', '0.00%', '50.00%', '50,00%'],
      ['m/d/yy', '50%', '0%', '50%', '50%'],
    ];
    const cells = rows.map(([displayFormat, input]) => createCellDataFromInput(input, {locale, dateOrderPreference: 'mdy', format: {displayFormat}}));
    expect(cells).toHaveLength(11);
    expect(cells.map(cell => cell.format?.displayFormat)).toEqual(rows.map(row => row[2]));
    expect(cells.map(cell => formatCellDisplay(cell, locale).text)).toEqual(rows.map(row => row[locale === 'en-US' ? 3 : 4]));
    expect(createCellDataFromInput('=DATE(2024,1,2)').format).toBeUndefined();
  });

  it('uses the regional case-insensitive predicate and keeps text input inert', () => {
    expect(createCellDataFromInput('13:30', {format: {displayFormat: 'M/D/YY'}}).format).toEqual({displayFormat: 'h:mm'});
    expect(createCellDataFromInput('1/2/2024 13:30', {format: {displayFormat: 'M/D/YY H:MM'}}).format).toEqual({displayFormat: 'M/D/YY H:MM'});
    expect(createCellDataFromInput('1/2/2024', {format: {displayFormat: '@'}})).toEqual({input: '1/2/2024', value: '1/2/2024', source: {kind: 'text'}, format: {displayFormat: '@'}});
  });

  it('pins the msheet epoch literal when time enters a custom date format', () => {
    const cell = createCellDataFromInput('13:30', {locale: 'en-US', format: {displayFormat: 'm/d/yyyy'}});
    expect(cell.value).toEqual({kind: 'number', value: 0.5625});
    expect(formatCellDisplay(cell, 'en-US').text).toBe('12/30/1899');
  });

  it.each(['5', 'abc', 'TRUE', '#N/A', '=1+1', ''])('keeps inferred formats when retyping %j', input => {
    const cells = ['1/2/2024', '50%'].map(initial => createCellDataFromInput(initial, {locale: 'en-US'}));
    for (const cell of cells) {cell.input = input; parseInput(cell);}
    expect(cells).toHaveLength(2);
    expect(cells.map(cell => cell.format)).toEqual([{displayFormat: 'm/d/yy'}, {displayFormat: '0%'}]);
  });

  it.each(['en-US', 'fr-FR'])('uses zero or two percent decimals in %s', locale => {
    const inputs = locale === 'en-US' ? ['50%', '1.5%', '1.234%', '12.5%', '1.50%'] : ['50%', '1,5%', '1,234%', '12,5%', '1,50%'];
    const cells = inputs.map(input => createCellDataFromInput(input, {locale}));
    expect(cells).toHaveLength(5);
    expect(cells.map(cell => cell.format)).toEqual([{displayFormat: '0%'}, {displayFormat: '0.00%'}, {displayFormat: '0.00%'}, {displayFormat: '0.00%'}, {displayFormat: '0.00%'}]);
  });

  it('every inferred code remains replaceable across every input shape', () => {
    const emitted = [...new Set(inputs.map(([input]) => createCellDataFromInput(input, {locale: 'en-US'}).format?.displayFormat))];
    expect(emitted).toEqual(['m/d/yy', 'd-mmm-yy', 'h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'm/d/yy h:mm', '0%', '0.00%']);
    for (const displayFormat of emitted) {
      const cells = inputs.map(([input]) => createCellDataFromInput(input, {locale: 'en-US', format: {displayFormat}}));
      expect(cells).toHaveLength(14);
      expect(cells.map(cell => cell.format?.displayFormat)).toEqual(matrixRows.find(([code]) => code === displayFormat)![1]);
    }
  });
});


it.each(['en-US', 'fr-FR'])('month-first names infer date-month-name formatting on General and replace time formats in %s', locale => {
  for (const displayFormat of ['General', 'h:mm']) {
    const cells = ['Jan-2-2024', 'Jan 2 2024'].map(input => createCellDataFromInput(input, {locale, format: {displayFormat}}));
    expect(cells).toHaveLength(2);
    expect(cells.map(cell => cell.value)).toEqual([{kind: 'number', value: 45293}, {kind: 'number', value: 45293}]);
    expect(cells.map(cell => cell.format)).toEqual([{displayFormat: 'd-mmm-yy'}, {displayFormat: 'd-mmm-yy'}]);
    expect(cells.map(cell => formatCellDisplay(cell, locale).text)).toEqual(['2-Jan-24', '2-Jan-24']);
  }
});


it('preserveDisplayFormat reparses date-time and percent values without replacing the held format', () => {
  const cells = ['12/31/1899 12:00:00 PM', '1.50%'].map(input => createCellDataFromInput(input, {
    locale: 'en-US', format: {displayFormat: 'h:mm'}, preserveDisplayFormat: true,
  }));
  expect(cells).toHaveLength(2);
  expect(cells.map(cell => cell.value)).toEqual([{kind: 'number', value: 1.5}, {kind: 'number', value: 0.015}]);
  expect(cells.map(cell => cell.format)).toEqual([{displayFormat: 'h:mm'}, {displayFormat: 'h:mm'}]);
  expect(cells.map(cell => cell.source)).toEqual([{kind: 'temporal', temporalKind: 'date-time'}, {kind: 'number', fractionDigits: 2, isPercent: true}]);
});
