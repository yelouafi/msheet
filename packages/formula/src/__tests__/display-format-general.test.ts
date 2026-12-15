import {expect, it} from 'vitest';
import {buildCurrencyDisplayFormat, formatCellDisplay, formatCellScalarValue, stepDisplayFormatFractionDigits} from '../display-format';
import {compileDisplayFormat} from '../display-format-compiler';

it.each([
  ['[Red]General', 1/3, '0,333333333333333'],
  ['0;-0;General', 0, '0'],
  ['"x"general', 1234.5, 'x1234,5'],
  ['[$-409]General', 1234.5, '1234,5'],
] as const)('cell General %s uses unformatted cell precision', (displayFormat, value, expected) => {
  expect(formatCellScalarValue({kind: 'number', value}, {displayFormat}, 'fr-FR', ',', '.')).toBe(expected);
});
it('preserves the color published alongside General text', () => {
  expect(formatCellDisplay({input: '0.5', value: {kind: 'number', value: 0.5}, format: {displayFormat: '[Red]General'}},
    'fr-FR', 'dmy', ',', '.')).toEqual({text: '0,5', color: '#ff0000'});
});
it('compiles one General part and rejects mixed placeholders', () => {
  const general = compileDisplayFormat('"x"General %');
  expect(general.sections).toHaveLength(1);
  expect(general.sections[0].parts).toEqual([
    {kind: 'literal', text: 'x'}, {kind: 'general'}, {kind: 'literal', text: ' '}, {kind: 'number', raw: '%'},
  ]);
  const invalid = compileDisplayFormat('0.0 General');
  expect(invalid.sections).toHaveLength(1);
  expect(invalid.sections[0].invalid).toBe(true);
  expect(formatCellScalarValue({kind: 'number', value: 1/3}, {displayFormat: '0.0 General'}, 'en-US', '.', ','))
    .toBe('0.333333333333333');
});
it.each([
  [44926.5, 'h:mm:ss.00', '.', '12:00:00.00'],
  [44926.5 + 0.5/86400, 'hh:mm:ss.00', ',', '12:00:00,50'],
  [44926.5 + 59.996/86400, 'hh:mm:ss.00', ',', '12:01:00,00'],
  [44926.5 + 59.996/86400, 'hh:mm:ss', ',', '12:01:00'],
  [44926 + 86399.996/86400, 'dd/mm/yyyy hh:mm:ss.00', ',', '01/01/2023 00:00:00,00'],
  [44926.5 + 0.1234/86400, 'ss.000', ',', '00,123'],
  [44926.5 + 0.5/86400, 'ss.0', ',', '00,5'],
  [1.5 + 0.5/86400, '[h]:mm:ss.00', ',', '36:00:00,50'],
  [1.5 + 59.996/86400, '[h]:mm:ss.00', ',', '36:01:00,00'],
  [1.5 + 59.996/86400, '[h]:mm:ss', ',', '36:01:00'],
  [1.5 + 0.5/86400, '[ss].0', ',', '129600,5'],
] as const)('cell fractional seconds %s %s', (value, displayFormat, decimal, expected) => {
  expect(formatCellScalarValue({kind: 'number', value}, {displayFormat}, 'en-US', decimal, ',')).toBe(expected);
});

it('rejects four fractional-second digits and displays the unformatted cell value', () => {
  const compiled = compileDisplayFormat('ss.0000');
  expect(compiled.sections).toHaveLength(1);
  expect(compiled.sections[0].invalid).toBe(true);
  expect(formatCellDisplay({input: '44926.5', value: {kind: 'number', value: 44926.5},
    format: {displayFormat: 'ss.0000'}}, 'fr-FR', 'dmy', ',', '.')).toEqual({text: '44926,5'});
});

it.each([
  [44926.5, '12:00:00.'],
  [44926.5 + 0.6/86400, '12:00:01.'],
] as const)('cell seconds with a bare decimal retain the canonical literal and round %s', (value, expected) => {
  const compiled = compileDisplayFormat('hh:mm:ss.');
  expect(compiled.sections).toHaveLength(1);
  expect(compiled.sections[0].invalid).toBeUndefined();
  expect(formatCellDisplay({input: '', value: {kind: 'number', value},
    format: {displayFormat: 'hh:mm:ss.'}}, 'fr-FR', 'dmy', ',', '.')).toEqual({text: expected});
});

it.each([
  [5/86400, '[ss]', '05'],
  [0.5, '[hh]:mm', '12:00'],
  [0.5/24, '[mm]:ss', '30:00'],
  [0, '[hh]', '00'],
  [0, '[mm]', '00'],
] as const)('cell elapsed units respect token width %s %s', (value, displayFormat, expected) => {
  expect(formatCellDisplay({input: '', value: {kind: 'number', value},
    format: {displayFormat}}, 'fr-FR', 'dmy', ',', '.')).toEqual({text: expected});
});

it('retains an escaped literal quote when decimal stepping serializes a format', () => {
  const stepped = stepDisplayFormatFractionDigits('0.0\\"', 1);
  expect(formatCellScalarValue({kind: 'number', value: 12.5}, {displayFormat: stepped}, 'en-US'))
    .toBe('12.50"');
});

it('preserves a literal quote in a generated currency format', () => {
  expect(formatCellScalarValue({kind: 'number', value: 12.5},
    {displayFormat: buildCurrencyDisplayFormat('A"B')}, 'en-US')).toBe('A"B12.50');
});
