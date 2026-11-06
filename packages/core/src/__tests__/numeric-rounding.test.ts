import {expect, it} from "vitest";
import {formatNumericForDisplay} from "../numeric";

it.each([
  ['0', 2 ** 60, '1152921504606850000'],
  ['0.000000000000000', 9.999999999999998, '10.000000000000000'],
  ['0.00', 0.125 - 2 ** -55, '0.13'],
  ['0.00', 1.005, '1.01'],
  ['0.00000000000000', 1.234567890123454, '1.23456789012345'],
  ['0.00000000000000', -1.234567890123454, '-1.23456789012345'],
  ['0.00000000000000E+00', 2 ** 60, '1.15292150460685E+18'],
  ['0.00000000000000E+00', 9.999999999999998, '1.00000000000000E+01'],
  ['0.00E+00', 1.005, '1.01E+00'],
  ['0 ?/?', 2 ** 60, '1152921504606850000    '],
  ['?/?', 2 ** 60, '1152921504606850000'],
  ['#,##0 ?/?', 2 ** 60, '1,152,921,504,606,850,000    '],
  ['0 ?/?', 9999999999999998, '10000000000000000    '],
] as const)('rounds 15 significant digits before format decimals: %s / %s', (pattern, value, expected) => {
  expect(formatNumericForDisplay({kind: 'number', value}, pattern, {locale: 'en-US'})).toBe(expected);
});

it('keeps generated scientific and standard values on the same decimal rounding path', () => {
  // Generated rather than imported: Excel rounds long numeric literals on read.
  const value = 1.2345678901234549 * 10 ** 20;
  expect(formatNumericForDisplay({kind: 'number', value}, '0.00000000000000E+00', {locale: 'en-US'}))
    .toBe('1.23456789012345E+20');
  expect(formatNumericForDisplay({kind: 'number', value}, '0', {locale: 'en-US'}))
    .toBe('123456789012345000000');
});

it('localizes the visible cell number display after significant rounding', () => {
  expect(formatNumericForDisplay({kind: 'number', value: 2 ** 60}, '#,##0', {locale: 'fr-FR', thousandsSeparator: '.'}))
    .toBe('1.152.921.504.606.850.000');
});
