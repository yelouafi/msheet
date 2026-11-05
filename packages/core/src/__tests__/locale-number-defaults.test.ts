import {expect, it, vi} from "vitest";
import {resolveNumericSeparators} from "../numeric";
import {resolveDefaultCurrencySymbol} from "../locale-settings";

it.each([
  ['en-US', '.', ',', 'USD', '$'],
  ['fr-FR', ',', '\u202f', 'EUR', '€'],
] as const)('pins %s numeric defaults to current ICU output', (locale, decimalSeparator, thousandsSeparator, currency, symbol) => {
  const parts = new Intl.NumberFormat(locale).formatToParts(12345.6);
  expect(parts.filter(part => part.type === 'decimal').map(part => part.value)).toEqual([decimalSeparator]);
  expect(parts.filter(part => part.type === 'group').map(part => part.value)).toEqual([thousandsSeparator]);
  const currencyParts = new Intl.NumberFormat(locale, {style: 'currency', currency, currencyDisplay: 'narrowSymbol'}).formatToParts(0);
  expect(currencyParts.filter(part => part.type === 'currency').map(part => part.value)).toEqual([symbol]);
  expect(resolveNumericSeparators({locale})).toEqual({decimalSeparator, thousandsSeparator});
  expect(resolveDefaultCurrencySymbol(locale)).toBe(symbol);
});

it('uses the normalized Settings locale table even when host Intl differs', () => {
  vi.spyOn(Intl, 'NumberFormat').mockImplementation(function () {
    return {formatToParts: () => [
      {type: 'decimal', value: ':'}, {type: 'group', value: '_'}, {type: 'currency', value: 'wrong'},
    ]} as Intl.NumberFormat;
  });
  try {
    expect(resolveNumericSeparators({locale: ' EN-us\n'})).toEqual({decimalSeparator: '.', thousandsSeparator: ','});
    expect(resolveNumericSeparators({locale: ' FR-fr '})).toEqual({decimalSeparator: ',', thousandsSeparator: '\u202f'});
    expect(resolveDefaultCurrencySymbol(' EN-us\n')).toBe('$');
    expect(resolveDefaultCurrencySymbol(' FR-fr ')).toBe('€');
    expect(resolveNumericSeparators({locale: 'de-AT'})).toEqual({decimalSeparator: ':', thousandsSeparator: '_'});
    expect(resolveDefaultCurrencySymbol('de-AT')).toBe('wrong');
  } finally {vi.restoreAllMocks();}
});
