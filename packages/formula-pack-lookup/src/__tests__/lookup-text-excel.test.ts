import {it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {runAuditCase} from "./harness";
for (const context of [{locale: "en-US", decimalSeparator: ".", text: "2.5"}, {locale: "fr-FR", decimalSeparator: ",", text: "2,5"}]) {
  it.each([
    ['MATCH(2.5,A1:A2,0)', {kind: "error", error: ErrorType.NA}],
    ['XMATCH(2.5,A1:A2)', {kind: "error", error: ErrorType.NA}],
    ['VLOOKUP(2.5,A1:B2,2,FALSE)', {kind: "error", error: ErrorType.NA}],
    ['HLOOKUP(2.5,A1:B2,2,FALSE)', {kind: "error", error: ErrorType.NA}],
    ['XLOOKUP(2.5,A1:A2,B1:B2)', {kind: "error", error: ErrorType.NA}],
    ['MATCH(3,A1:A3,1)', 3],
  ] as const)(`${context.locale} lookup keeps numeric text distinct %s`, (formula, expected) => runAuditCase({formula,
    grid: [[context.text, context.text], [context.text, context.text], [2.5, 10]], context, expected}));
}
for(const context of [{locale:'en-US',decimalSeparator:'.',thousandsSeparator:',',text:'2.5'},
 {locale:'fr-FR',decimalSeparator:',',thousandsSeparator:'.',text:'2,5'}]) {
 it('loc19 MATCH retains text identity under '+context.locale,()=>runAuditCase({formula:`MATCH("${context.text}",A1:A3,0)`,context,grid:[[context.text],[context.text==='2.5'?'2,5':'2.5'],[2.5]],expected:1}));
}
