import {expect,it} from "vitest";
import {parseNumericInputDetailsWithResolvedSeparators} from "../numeric";
it('parses resolved separators without locale discovery, retaining VALUE percent metadata',()=>{
 expect(parseNumericInputDetailsWithResolvedSeparators('1.234,5',{decimalSeparator:',',thousandsSeparator:'.'}))
  .toEqual({value:{kind:'number',value:1234.5},isPercent:false,fractionDigits:1});
 expect(parseNumericInputDetailsWithResolvedSeparators('2,5%',{decimalSeparator:',',thousandsSeparator:'.'}))
  .toEqual({value:{kind:'number',value:0.025},isPercent:true,fractionDigits:1});
 expect(parseNumericInputDetailsWithResolvedSeparators('2.5',{decimalSeparator:',',thousandsSeparator:'.'})).toBeNull();
});

it.each([
  ['1.1%', 0.011], ['56.7%', 0.567], ['0.7%', 0.007],
  ['1.1e2%', 1.1], ['5.67e+1%', 0.567], ['7e-1%', 0.007],
  ['10000000000000001%', 100000000000000.02],
])('parses percent %s by shifting the decimal exponent exactly', (input, value) => {
  expect(parseNumericInputDetailsWithResolvedSeparators(input, {decimalSeparator: '.', thousandsSeparator: ','})?.value)
    .toEqual({kind: 'number', value});
  expect(parseNumericInputDetailsWithResolvedSeparators(input.replace('.', ','), {decimalSeparator: ',', thousandsSeparator: ' '})?.value)
    .toEqual({kind: 'number', value});
});

 it.each(['1e309', '-1e309'])('rejects non-finite numeric portions before percent scaling: %s', input => {
  for (const decimalSeparator of ['.', ',']) {
    const separators = {decimalSeparator, thousandsSeparator: ' '};
    expect(parseNumericInputDetailsWithResolvedSeparators(input, separators)).toBeNull();
    expect(parseNumericInputDetailsWithResolvedSeparators(`${input}%`, separators)).toBeNull();
  }
 });
