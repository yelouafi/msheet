import {it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {runAuditCase} from "./harness";
for (const context of [{locale: "en-US", decimalSeparator: ".", text: "2.5"}, {locale: "fr-FR", decimalSeparator: ",", text: "2,5"}]) {
  it.each([
    ['LOOKUP(3,2.5)', 2.5], ['LOOKUP(3,A1:A3)', 2.5],
    ['LOOKUP(3,A1:B3)', 10], ['LOOKUP(3,A1:B2)', {kind: "error", error: ErrorType.NA}],
    ['LOOKUP(2.5,A1:A2)', {kind: "error", error: ErrorType.NA}],
    ['LOOKUP(3,A1:A2)', {kind: "error", error: ErrorType.NA}],
  ] as const)(`${context.locale} lookup keeps numeric text distinct %s`, (formula, expected) => runAuditCase({formula,
    grid: [[context.text, context.text], [context.text, context.text], [2.5, 10]], context, expected}));
}
for(const context of [{locale:'en-US',decimalSeparator:'.',thousandsSeparator:',',text:'2.5'},
 {locale:'fr-FR',decimalSeparator:',',thousandsSeparator:'.',text:'2,5'}]) {
 it.each([['CHOOSE(A1,"a","b","c")','b'],['INDEX(A3:A4,A1)','second']] as const)
 (`${context.locale} loc19 numeric indexes probed through cells %s`,(formula,expected)=>runAuditCase({formula,expected,context,grid:[[context.text],[null],['first'],['second']]}));
}
