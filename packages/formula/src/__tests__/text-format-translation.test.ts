import {expect, it} from 'vitest';
import {translateTextFormat} from '../text-format-translation';

const comma = {decimalSeparator: ',', thousandsSeparator: '.'};
const us = {decimalSeparator: '.', thousandsSeparator: ','};
it.each([
  ['#,##0.00', '#.##0,00'], ['0.00', '0,00'], ['0,00', '0.00'],
  ['0..', '0,,'], ['0,0E+00', '0.0E+00'], ['0,0E-00', '0.0E-00'],
  ['".,;"0,0', '".,;"0.0'], ['0,0\\.', '0.0\\.'], ['0,0\\,', '0.0\\,'],
  ['0,0_.', '0.0_.'], ['0,0*,', '0.0*,'], ['0,0_;', '0.0_;'],
  ['0,0*;', '0.0*;'], ['[$€-40C]#.##0,00', '[$€-40C]#,##0.00'],
  ['[Red][>1000,5]0,0;0', '[Red][>1000.5]0.0;0'],
  ['[>1000,5]"big";"small"', '[>1000.5]"big";"small"'],
  ['dd.mm.yyyy', 'dd\\.mm\\.yyyy'], ['dd,mm,yyyy', 'dd\\,mm\\,yyyy'],
  ['hh:mm:ss,00', 'hh:mm:ss.00'], ['[s],000', '[s].000'], ['[ss],0', '[ss].0'],
  ['"a""b"0', '"a""b"0'], ['[$-409]General', '[$-409]General'],
] as const)('translates shared tokens %s', (format, expected) => {
  expect(translateTextFormat(format, comma)).toEqual({valid: true, format: expected});
});
it.each(['0.00', '#,##0.00', '0.0E+00', '"x"General', '0.0_.', '0.0*,', '[>1000.5]0.0;0', 'dd.mm.yyyy', 'ss.00'])
  ('en-US identity %s', format => expect(translateTextFormat(format, us)).toEqual({valid: true, format}));
it('escapes leftover punctuation using resolved separators', () => {
  expect(translateTextFormat('0.00', {decimalSeparator: ',', thousandsSeparator: ' '}))
    .toEqual({valid: true, format: '0\\.00'});
  expect(translateTextFormat('0,00', {decimalSeparator: '.', thousandsSeparator: ' '}))
    .toEqual({valid: true, format: '0\\,00'});
});
it('translates condition numbers using a resolved middle-dot decimal separator', () => {
  expect(translateTextFormat('[>1000·5]"big";"small"', {decimalSeparator: '·', thousandsSeparator: ','}))
    .toEqual({valid: true, format: '[>1000.5]"big";"small"'});
});
it.each([' ', '\u00a0', '\u202f'])('unprobed (no France region): grouping spaces %j', thousandsSeparator => {
  const separators = {decimalSeparator: ',', thousandsSeparator};
  for (const space of [' ', '\u00a0', '\u202f']) {
    expect(translateTextFormat(`#${space}##0,0`, separators)).toEqual({valid: true, format: '#,##0.0'});
    expect(translateTextFormat(`0${space}`, separators)).toEqual({valid: true, format: `0${space}`});
    expect(translateTextFormat(`${space}0`, separators)).toEqual({valid: true, format: `${space}0`});
  }
});
it('rejects the foreign decimal after seconds and in conditions', () => {
  expect(translateTextFormat('hh:mm:ss.00', comma)).toEqual({valid: false});
  expect(translateTextFormat('[>1000.5]0', comma)).toEqual({valid: false});
});
it('retains translation results across separator changes and many formats', () => {
  expect(translateTextFormat('0,00', comma)).toEqual({valid: true, format: '0.00'});
  expect(translateTextFormat('0,00', us)).toEqual({valid: true, format: '0,00'});
  for (let index = 0; index < 130; index++) {
    expect(translateTextFormat(`"${index}"0,0`, comma)).toEqual({valid: true, format: `"${index}"0.0`});
  }
  expect(translateTextFormat('0,00', comma)).toEqual({valid: true, format: '0.00'});
});
