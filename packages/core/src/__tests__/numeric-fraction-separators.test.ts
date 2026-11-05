import {expect, it} from 'vitest';
import {formatNumericForDisplay, numberBackend} from '../numeric';

it('ignores grouping tokens between fractional placeholders and retains their positions', () => {
  expect(formatNumericForDisplay(numberBackend.fromNumber(2360.87), '#.##0,00',
    {decimalSeparator: ',', thousandsSeparator: '.'})).toBe('2360,87000');
  expect(formatNumericForDisplay(numberBackend.fromNumber(1234.5), '#.##0,00',
    {decimalSeparator: ',', thousandsSeparator: '.'})).toBe('1234,5000');
});
