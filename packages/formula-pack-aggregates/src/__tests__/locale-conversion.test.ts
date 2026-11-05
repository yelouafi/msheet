import {it} from "vitest";
import {runAuditCase} from "./harness";
for(const context of [{locale:"en-US",decimalSeparator:".",thousandsSeparator:","},
 {locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."}]) {
 it.each([['MEDIAN(A1:A3)',2.5],['MEDIAN(A1)',{kind:'error',error:'#NUM!'}]] as const)
 (`${context.locale} loc19 range text is skipped %s`,(formula,expected)=>runAuditCase({formula,expected,context,grid:[["2,5"],["2.5"],[2.5]]}));
}
