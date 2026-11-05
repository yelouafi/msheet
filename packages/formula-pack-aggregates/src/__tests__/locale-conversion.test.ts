import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase} from "./harness";
for(const context of [{locale:"en-US",decimalSeparator:".",thousandsSeparator:","},
 {locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."}]) {
 it.each([['MEDIAN(A1:A3)',2.5],['MEDIAN(A1)',{kind:'error',error:'#NUM!'}]] as const)
 (`${context.locale} loc19 range text is skipped %s`,(formula,expected)=>runAuditCase({formula,expected,context,grid:[["2,5"],["2.5"],[2.5]]}));
}

const temporalContext = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".",
 dateOrderPreference: "dmy" as const, clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
it.each([
 ['COUNTIF(B12,"1/2")', 1], ['COUNTIF(A6,46054)', 1], ['COUNTIF(A1:A3,"1/2")', 0],
] as const)("loc21/23/25 numeric partial-date criteria both sides %s", (formula, expected) => {
 runAuditCase({formula, context: temporalContext, cells: {"11,1": 46054, "5,0": "1/2", "0,0": 1, "1,0": 2, "2,0": 3}, expected});
});
