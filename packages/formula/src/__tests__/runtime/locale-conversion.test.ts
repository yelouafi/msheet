import {captureEvaluationClock} from "@msheet/core/temporal";
import {collectNumbers} from "../../function-groups/shared";
import {evaluate} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";
import {numberBackend} from "@msheet/core/numeric";
import {resolveValueConversion,coerceScalarToText,coerceScalarToNumeric} from "../../coercion";
import {getWholeDateSerialArg} from "../../date-runtime";
import {expect,it} from "vitest";
import {runAuditCase, err, ErrorType} from "../../test-utils/conformity";
const probe = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".", dateOrderPreference: "dmy" as const};
it.each([
 ['"2,5"*1', 2.5], ['"3,5"+"1,5"', 5], ['" 2,5 "*1', 2.5], ['"+2,5"*1', 2.5],
 ['"2.5"*1', err(ErrorType.VALUE)], ['"1.234,5"*1', 1234.5], ['"2.500"*1', 2500],
 ['"1 234,5"*1', err(ErrorType.VALUE)], ['"1 234,5"*1', err(ErrorType.VALUE)], ['"1,234.5"*1', err(ErrorType.VALUE)],
 ['"2,5E3"*1', 2500], ['""*1', err(ErrorType.VALUE)], ['" "*1', err(ErrorType.VALUE)],
 ['A1*1', 2.5], ['A2*1', err(ErrorType.VALUE)], ['A3*1', err(ErrorType.VALUE)], ['A4*1', 0],
 ['"2,5"=2.5', false], ['"2,5">"10"', true], ['2.5&""', '2,5'], ['1.5E300&""', '1,5E+300'],
] as const)("loc19 numbers-only conversion %s (A1/A2 numeric text probed through cells)", (formula, expected) =>
 runAuditCase({formula, expected, context:probe, grid:[["2,5"],["2.5"],[""]]}));
it.each([
 ['"2.5"*1',2.5], ['"2,5"*1',err(ErrorType.VALUE)], ['"1,234.5"*1',1234.5], ['"2.5E3"*1',2500],
 ['""*1',err(ErrorType.VALUE)], ['" "*1',err(ErrorType.VALUE)], ['A1*1',2.5], ['A2*1',err(ErrorType.VALUE)],
 ['A3*1',err(ErrorType.VALUE)], ['A4*1',0], ['2.5&""','2.5'],
] as const)("en-US numeric mirror %s", (formula, expected)=>runAuditCase({formula,expected,grid:[["2.5"],["2,5"],[""]]}));

it("resolves and freezes auto separators and browser date order from the workbook locale",()=>{
 const conversion=resolveValueConversion({locale:"fr-FR",decimalSeparator:"",thousandsSeparator:"",dateOrderPreference:"browser",currencySymbol:"MAD"},numberBackend);
 expect(Object.isFrozen(conversion)).toBe(true);
 expect(conversion).toMatchObject({decimalSeparator:",",thousandsSeparator:"\u202f",dateOrder:"dmy",locale:"fr-FR",currencySymbol:"MAD"});
 expect(coerceScalarToText(numberBackend.fromNumber(2.5),{clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion})).toBe("2,5");
 expect(coerceScalarToNumeric("1\u202f234,5",{clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion})).toEqual({kind:"number",value:1234.5});
});

it("whole-date serial numeric arguments share workbook conversion before truncation",()=>{
 const comma={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion:resolveValueConversion(probe,numberBackend),numeric:numberBackend,
  currentSheet:"Sheet1",getCellValue:()=>null,getRangeValues:()=>[]};
 const dot={...comma,conversion:resolveValueConversion({locale:"en-US"},numberBackend)};
 expect(getWholeDateSerialArg("2,5",comma)).toBe(2);
 expect(getWholeDateSerialArg("-2,5",comma)).toBe(-2);
 expect(getWholeDateSerialArg("2.5",comma)).toMatchObject({type:ErrorType.VALUE});
 expect(getWholeDateSerialArg("2.5",dot)).toBe(2);
 expect(getWholeDateSerialArg("2,5",dot)).toMatchObject({type:ErrorType.VALUE});
 expect(getWholeDateSerialArg("",comma)).toMatchObject({type:ErrorType.VALUE});
 expect(getWholeDateSerialArg(null,comma)).toBe(0);
});

for(const settings of [{locale:"en-US",decimalSeparator:".",thousandsSeparator:",",text:"2.5"},probe]) {
 it(`${settings.locale} shared numeric collector skips range and single-reference text but converts direct text`,()=>{
  const values=[["2,5"],["2.5"],[numberBackend.fromNumber(2.5)]];
  const ctx={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion:resolveValueConversion(settings,numberBackend),numeric:numberBackend,currentSheet:"Sheet1",
   getCellValue:(_sheet:string,row:number)=>values[row]?.[0]??null,getRangeValues:()=>values};
  expect(collectNumbers([parse(tokenize("A1:A3"))],ctx,evaluate)).toEqual([{kind:"number",value:2.5}]);
  expect(collectNumbers([parse(tokenize("A1"))],ctx,evaluate)).toEqual([]);
  expect(collectNumbers([parse(tokenize(settings.decimalSeparator===","?'"2,5"':'"2.5"'))],ctx,evaluate)).toEqual([{kind:"number",value:2.5}]);
 });
}
