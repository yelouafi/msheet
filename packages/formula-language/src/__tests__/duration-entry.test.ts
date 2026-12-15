import {expect, it} from 'vitest';
import {createCellDataFromInput, parseInput} from '../cell-input';
import {formatCellDisplay} from '@msheet/formula/display-format';

it.each([
  ['General', ['[h]:mm:ss', 'h:mm', 'mm:ss.0', 'm/d/yy', undefined]],
  ['m/d/yy', ['[h]:mm:ss', 'h:mm', 'mm:ss.0', 'm/d/yy', undefined]],
  ['0%', ['[h]:mm:ss', 'h:mm', 'mm:ss.0', 'm/d/yy', undefined]],
  ['h:mm', ['h:mm', 'h:mm', 'h:mm', 'm/d/yy', undefined]],
  ['h:mm:ss', ['h:mm:ss', 'h:mm:ss', 'h:mm:ss', 'm/d/yy', undefined]],
  ['[h]:mm:ss', ['[h]:mm:ss', '[h]:mm:ss', '[h]:mm:ss', 'm/d/yy', undefined]],
  ['mm:ss.0', ['mm:ss.0', 'mm:ss.0', 'mm:ss.0', 'm/d/yy', undefined]],
  ['[h]:mm', ['[h]:mm', '[h]:mm', '[h]:mm', '[h]:mm', '[h]:mm']],
  ['0.00', ['0.00', '0.00', '0.00', '0.00', '0.00']],
  ['yyyy-mm-dd', ['yyyy-mm-dd', 'yyyy-mm-dd', 'yyyy-mm-dd', 'yyyy-mm-dd', 'yyyy-mm-dd']],
  ['mmss.0', ['mmss.0', 'mmss.0', 'mmss.0', 'mmss.0', 'mmss.0']],
  ['0.00E+00', ['[h]:mm:ss', 'h:mm', 'mm:ss.0', 'm/d/yy', undefined]],
  ['# ?/?', ['[h]:mm:ss', 'h:mm', 'mm:ss.0', 'm/d/yy', undefined]],
  ['# ??/??', ['[h]:mm:ss', 'h:mm', 'mm:ss.0', 'm/d/yy', undefined]],
] as const)('DUR-b replacement matrix %s', (displayFormat, expected) => {
  const cells = ['30:00', '13:30', '12:30.5', '1/2/2024', '1:75'].map(input => createCellDataFromInput(input, {
    locale: 'en-US', format: {displayFormat, bold: true},
  }));
  expect(cells).toHaveLength(5);
  expect(cells.map(cell => cell.format?.displayFormat)).toEqual(expected);
  expect(cells.map(cell => cell.format?.bold)).toEqual([true, true, true, true, true]);
  expect(cells.map(cell => cell.value)).toEqual([1.25, 0.5625, 750.5/86400, 45293, 0.09375].map(value => ({kind: 'number', value})));
});

it.each(['en-US', 'fr-FR'])('DUR-b overflow is a canonical numeric source in %s', locale => {
  const cell = createCellDataFromInput('1:75', {locale});
  expect(cell.format).toBeUndefined();
  expect(cell.source).toEqual({kind: 'number', fractionDigits: 0, isPercent: false});
  expect(cell.value).toEqual({kind: 'number', value: 0.09375});
  expect(cell.input).toBe(locale === 'fr-FR' ? '0,09375' : '0.09375');
});

it.each([
  ['30:00', '30:00:00', 1.25, '[h]:mm:ss', '30:00:00'],
  ['12:30.0001', '0:12:30.0', 750/86400, 'mm:ss.0', '12:30.0'],
  ['12:30.5', '0:12:30.5', 750.5/86400, 'mm:ss.0', '12:30.5'],
  ['30:00:00.5', '30:00:00.5', 108000.5/86400, 'mm:ss.0', '00:00.5'],
  ['1/2/1800 12:30:15.5', '1/2/1800 12:30:15.5', -36522 + 45015.5/86400, 'mm:ss.0', '30:15.5'],
  ['1/2/2024 12:30:15.5', '1/2/2024 12:30:15.5', 45293 + 45015.5/86400, 'mm:ss.0', '30:15.5'],
] as const)('DUR-b committed %s reparses losslessly', (input, committed, value, displayFormat, display) => {
  const cell = createCellDataFromInput(input, {locale: 'en-US'});
  expect(cell.input).toBe(committed);
  expect(cell.value).toEqual({kind: 'number', value});
  expect(cell.format).toEqual({displayFormat});
  expect(formatCellDisplay(cell, 'en-US').text).toBe(display);
  const reloaded = createCellDataFromInput(cell.input, {locale: 'en-US'});
  expect(reloaded.value).toEqual(cell.value);
  expect(reloaded.format).toEqual(cell.format);
});

it('DUR-b localized fractions honor explicit separators and sticky formats', () => {
  const cell = createCellDataFromInput('12:30,5', {locale: 'en-US', decimalSeparator: ','});
  expect(cell.value).toEqual({kind: 'number', value: 750.5/86400});
  expect(cell.input).toBe('0:12:30,5');
  expect(cell.format).toEqual({displayFormat: 'mm:ss.0'});
  cell.input = '13:30'; parseInput(cell, undefined, 'en-US');
  expect(cell.format).toEqual({displayFormat: 'mm:ss.0'});
  const duration = createCellDataFromInput('30:00', {locale: 'en-US'});
  duration.input = '5'; parseInput(duration);
  expect(duration.value).toEqual({kind: 'number', value: 5});
  expect(duration.format).toEqual({displayFormat: '[h]:mm:ss'});
  expect(createCellDataFromInput('12:30.5', {locale: 'fr-FR'}).source).toEqual({kind: 'text'});
  expect(createCellDataFromInput('12:30,5', {locale: 'en-US'}).source).toEqual({kind: 'text'});
});

it.each(['1:30:75 PM', '24:60:00.5'])('DUR-b invalid overflow %s stays text on entry', input => {
  const cell = createCellDataFromInput(input, {locale: 'en-US'});
  expect(cell).toEqual({input, value: input, source: {kind: 'text'}});
});

it('DUR-b date plus duration commits as a General numeric literal', () => {
  const cell = createCellDataFromInput('1/2/2024 30:00', {locale: 'en-US'});
  expect(cell).toEqual({input: '45294.25', value: {kind: 'number', value: 45294.25},
    source: {kind: 'number', fractionDigits: 0, isPercent: false}});
});


it.each([
  ['12:30.1236', '0:12:30.124', 750.124],
  ['12:30.9996', '0:12:31.0', 751],
  ['12:30.1234', '0:12:30.123', 750.123],
  ['12:59.9999', '0:13:00.0', 780],
] as const)('DUR-b commits rounded fraction %s with its fractional format', (input, committed, seconds) => {
  for (const locale of ['en-US', 'fr-FR']) {
    const localize = (text: string) => text.replace('.', locale === 'fr-FR' ? ',' : '.');
    const cell = createCellDataFromInput(localize(input), {locale});
    expect(cell).toEqual({input: localize(committed), value: {kind: 'number', value: seconds/86400},
      source: {kind: 'temporal', temporalKind: 'time'}, format: {displayFormat: 'mm:ss.0'}});
    const reparsed = createCellDataFromInput(cell.input, {locale});
    expect(reparsed.value).toEqual(cell.value);
    expect(reparsed.format).toEqual(cell.format);
  }
});

it.each(['h:mm', 'm/d/yy'])('DUR-b probed date plus fraction format on %s', displayFormat => {
  const cell = createCellDataFromInput('1/2/2024 12:30:15.5', {locale: 'en-US', format: {displayFormat}});
  expect(cell.value).toEqual({kind: 'number', value: 45293 + 45015.5/86400});
  expect(cell.input).toBe('1/2/2024 12:30:15.5');
  expect(cell.format).toEqual({displayFormat: displayFormat === 'h:mm' ? 'h:mm' : 'mm:ss.0'});
});
