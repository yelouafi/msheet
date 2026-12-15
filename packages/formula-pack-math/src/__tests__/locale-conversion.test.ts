import {it} from "vitest";
import {runAuditCase} from "./harness";
for(const context of [{locale:'en-US',decimalSeparator:'.',thousandsSeparator:',',text:'2.5'},
 {locale:'fr-FR',decimalSeparator:',',thousandsSeparator:'.',text:'2,5'}]) {
 it.each([[`INT("${context.text}")`,2],[`ABS("-${context.text}")`,2.5],['LCM(A1:A3)',2],['MULTINOMIAL(A1:A3)',1]] as const)
 (`${context.locale} numeric parameters and integer range text %s`,(formula,expected)=>runAuditCase({formula,expected,context,grid:[['4'],['6'],[2]]}));
}
