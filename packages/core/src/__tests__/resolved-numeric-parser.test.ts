import {expect,it} from "vitest";
import {parseNumericInputDetailsWithResolvedSeparators} from "../numeric";
it('parses resolved separators without locale discovery, retaining VALUE percent metadata',()=>{
 expect(parseNumericInputDetailsWithResolvedSeparators('1.234,5',{decimalSeparator:',',thousandsSeparator:'.'}))
  .toEqual({value:{kind:'number',value:1234.5},isPercent:false,fractionDigits:1});
 expect(parseNumericInputDetailsWithResolvedSeparators('2,5%',{decimalSeparator:',',thousandsSeparator:'.'}))
  .toEqual({value:{kind:'number',value:0.025},isPercent:true,fractionDigits:1});
 expect(parseNumericInputDetailsWithResolvedSeparators('2.5',{decimalSeparator:',',thousandsSeparator:'.'})).toBeNull();
});
