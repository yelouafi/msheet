import {expect, it} from 'vitest';
import {formatNumericForDisplay} from '../numeric';

// Canonical formats, with literal Excel loc28/29/32/36 results localized to en-US.
it.each([
  [12, '000-00-0000', '000-00-0012'],
  [123456789, '000-00-0000', '123-45-6789'],
  [1234.5, '000-00-0000', '000-00-1235'],
  [1234567890123, '000-00-0000', '1234567-89-0123'],
  [-1234, '000-00', '-012-34'],
  [1234.5, '0-0.0', '123-4.5'],
  [1234.56, '0.0-0', '1234.5-6'],
  [1, '0.#-#', '1.-'],
  [1234.56, '0.0\\x0', '1234.5x6'],
  [1234567, '#,##0-0', '1,234,56-7'],
  [1234567, '0-#,##0', '1,23-4,567'],
  [5, '#-#', '-5'], [5, '0-#', '0-5'], [0, '#-#', '-'], [12, '#-0-#', '-1-2'],
  [1234.5, '0\\,0', '123,5'], [1234.5, '0\\.0', '123.5'],
  [1234.5, '0","0', '123,5'], [1234.5, '0"-"0', '123-5'],
  [1234.5, '0 "x" 0', '123 x 5'],
  [1234.5, '0 000.0', '1 234.5'], [1234.5, '0 00.0', '12 34.5'],
  [123456, '0 0 0', '1234 5 6'],
] as const)('positions literal digits %s / %s', (value, pattern, expected) => {
  expect(formatNumericForDisplay({kind: 'number', value}, pattern, {locale: 'en-US'})).toBe(expected);
});

it.each([
  // Excel loc39, with canonical en-US separators.
  [12345, '00.0E+0', '01.2E+4'],
  [0.5, '00.0E+0', '50.0E-2'],
  [12345.678, '##0.0E+0', '12.3E+3'],
  [999.95, '##0.0E+0', '1.0E+3'],
  [-0.00099995, '##0.0E+0', '-1.0E-3'],
  [0.00012345, '##0.0E+0', '123.5E-6'],
  [1234567, '##0.0E+0', '1.2E+6'],
  [-12345, '##0.00E+00', '-12.35E+03'],
  [123, '##0.0E+0', '123.0E+0'],
  [1234, '#0.0E+0', '12.3E+2'],
  [12345, '###.##E+00', '12.35E+03'],
  [0, '##0.0E+0', '000.0E+0'],
] as const)('renders engineering exponent %s / %s', (value, pattern, expected) => {
  expect(formatNumericForDisplay({kind: 'number', value}, pattern, {locale: 'en-US'})).toBe(expected);
});

// Excel loc37/38: scientific percent signs are literal, including unescaped ones.
it.each([
  [0.5, '0.0E+00%%', '5.0E-01%%'],
  [0.5, '0.0E+00%', '5.0E-01%'],
  [0.5, '%0.0E+00', '%5.0E-01'],
  [12345, '0.00E+00%', '1.23E+04%'],
  [0.5, '0.0E+00\\%', '5.0E-01%'],
] as const)('renders scientific percent literally %s / %s', (value, pattern, expected) => {
  expect(formatNumericForDisplay({kind: 'number', value}, pattern, {locale: 'en-US'})).toBe(expected);
});

it.each([
  [0.5, '0.0%%', '5000.0%%'], [0.5, '0%%', '5000%%'], [0.05, '%0.0', '%5.0'],
  [0.5, '0.0%\\%', '50.0%%'], [0.5, '0.0%"%"', '50.0%%'],
  [0.5, '0%0', '5%0'], // Excel loc39: percent between digit placeholders.
] as const)('scales only unescaped percent %s / %s', (value, pattern, expected) => {
  expect(formatNumericForDisplay({kind: 'number', value}, pattern, {locale: 'en-US'})).toBe(expected);
});

it.each([
  [0.5, '# ?/?%%', '5000    %%'], [0.5, '# ?/?%', '50    %'],
  [0, '# ?/??', '0     '], [0, '# ??/??', '0      '],
  [0.25, '# ?/?', ' 1/4'], [-0.25, '# ?/?', '- 1/4'],
  [0.25, '# ??/??', '  1/4 '], [0, '# ?/?', '0    '],
  [2, '# ?/?', '2    '], [2, '0 ?/?', '2    '], [0, '0 ?/?', '0    '],
  [1.25, '# ?/?', '1 1/4'], [1234.5, '#,##0 ?/?', '1,234 1/2'],
  [1234.5, '0 ?/?', '1234 1/2'],
] as const)('aligns fractions %s / %s', (value, pattern, expected) => {
  expect(formatNumericForDisplay({kind: 'number', value}, pattern, {locale: 'en-US'})).toBe(expected);
});
