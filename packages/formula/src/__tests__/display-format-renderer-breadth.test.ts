import {expect, it} from 'vitest';
import {formatCellDisplay} from '../display-format';

it.each([
  ['integer literals', '000-00-0000', 123456789, '123-45-6789'],
  ['engineering exponent', '##0.0E+0', 12345.678, '12.3E+3'],
  ['engineering mandatory zero padding (Excel loc39)', '00.0E+0', 12345, '01.2E+4'],
  ['engineering positive carry', '##0.0E+0', 999.95, '1.0E+3'],
  ['engineering negative carry', '##0.0E+0', -0.00099995, '-1.0E-3'],
  ['scientific literal percent', '0.0E+00%', 0.5, '5.0E-01%'],
  ['fraction repeated percent', '# ?/?%%', 0.5, '5000    %%'],
  ['empty fractional literal', '0.#-#', 1, '1.-'],
  ['wide denominator zero padding', '# ?/??', 0, '0     '],
  ['wide fraction zero padding', '# ??/??', 0, '0      '],
  ['repeated percent', '0%%', 0.5, '5000%%'],
  ['zero fraction spacing', '# ?/?', 0, '0    '],
  ['empty whole fraction spacing', '# ?/?', 0.25, ' 1/4'],
] as const)('cell display shares %s', (_feature, displayFormat, value, text) => {
  expect(formatCellDisplay({input: String(value), value: {kind: 'number', value},
    format: {displayFormat}}, 'en-US')).toEqual({text});
});

it('cell display keeps canonical fractional literals with comma workbook separators', () => {
  expect(formatCellDisplay({input: '1234.56', value: {kind: 'number', value: 1234.56},
    format: {displayFormat: '0.0-0'}},
    'fr-FR', 'dmy', ',', '.'))
    .toEqual({text: '1234,5-6'});
});
