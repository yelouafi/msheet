import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase} from "./harness";
const context={locale:"fr-FR",decimalSeparator:",",thousandsSeparator:".",dateOrderPreference:"dmy" as const,currencySymbol:"MAD",clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
const grid=[[5],[-5],[.05],["€5"],["(5)"],["1/2"],["1.2345"],["5€"],["MAD5"]];
it.each([
 ['COUNTIF(A1,"€5")',0],['COUNTIF(A1,"MAD5")',1],['COUNTIF(A2,"(5)")',1],['COUNTIF(A3,"%5")',1],
 ['COUNTIF(A4,5)',1],['COUNTIF(A5,-5)',1],['COUNTIF(A7,12345)',1],['COUNTIF(A8,5)',1],['COUNTIF(A9,5)',1],
 ['COUNTIF(A4,">0")',0],['SUMIF(A4,5)',0],['COUNTIFS(A7,"=1.2345")',1],
 ['SUM(A4:A9)',0],['COUNT(A4:A9)',0],['SUM("€5")',5],['COUNT("€5")',1],
 ['SUM("%5")',.05],['SUM("(5)")',-5],['COUNT("1.2345")',1],
 ['COUNTIF(A1,"mad5")',0],['COUNTIF(A1,"=€5")',0],['COUNTIF(A1,"=MAD5")',1],
] as const)("loc23 criteria side-specific currency and range skipping %s",(formula,expected)=>runAuditCase({formula,expected,grid,context}));
it("criteria accept euro as the default fr-FR workbook currency",()=>{
 runAuditCase({formula:'COUNTIF(A1,"€5")',grid:[[5]],context:{...context,currencySymbol:""},expected:1});
});
it.each([["%5",.05],["(5)",-5],["1.2345",12345],["MAD5",5],["31/12/2022",44926],["1-Feb",46054]] as const)(
 "criteria share full grammar on both equality sides %s",(text,value)=>{
 runAuditCase({formula:'COUNTIF(A1,A2)',grid:[[value],[text]],context,expected:1});
 runAuditCase({formula:'COUNTIF(A1,A2)',grid:[[text],[value]],context,expected:1});
});
