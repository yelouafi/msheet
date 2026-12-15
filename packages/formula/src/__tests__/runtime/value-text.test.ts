import {captureEvaluationClock} from "@msheet/core/temporal";
import {expect, expectTypeOf, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {coerceScalarToNumeric, resolveValueConversion} from "../../coercion";
import {runAuditCase} from "../../test-utils/conformity";
const now = new Date("2026-11-05T12:00:00Z");
const probe = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".", dateOrderPreference: "dmy" as const};
const ctx = {conversion: resolveValueConversion(probe, numberBackend), clock: captureEvaluationClock(now)};
// Excel 16.114.1 loc21/23. These are formula grammar, not cell-input grammar.
it.each([
 ["50%", .5], ["2,5%", .025], ["2,5 %", .025], ["%5", .05],
 ["(5)", -5], ["(2,5%)", -.025], ["-2,5%", -.025],
 ["1e3", 1000], ["2,5e-3", .0025], ["2,5E3", 2500],
 [",5", .5], ["5,", 5], ["1.234", 1234], ["1.234,", 1234],
 ["1.2345", 12345], ["1234.567",1234567], ["12.345.678", 12345678],
 ["€5", 5], ["€ 5", 5], ["5€", 5], ["5 €", 5],
 ["-€5", -5], ["€-5", -5], ["(€5)", -5], ["€(5)", -5],
 ["31/12/2022", 44926], ["31/12/22", 44926], ["2022-12-31", 44926],
 ["2022/12/31", 44926], ["31-Dec-2022", 44926], ["1 Feb 2022", 44593],
 ["31/12/2022 14:30", 44926.604166666664], ["31/12/2022 2:30 PM", 44926.604166666664],
 ["14:30", .6041666666666666], ["2:30 PM", .6041666666666666],
 ["2:30 AM", .10416666666666667], ["13:00:30", .5420138888888889],
 ["1-Feb", 46054], ["2-Feb",46055],
] as const)("shared formula parser reads %j", (text, value) => {
 expect(coerceScalarToNumeric(text, ctx)).toEqual({kind: "number", value});
});
it.each([".5", "1.23", "1.23.456", "2.50", "0x10", "TRUE", "1/0", "0/1",
 "$5", "£5", "¥5", "mad5", "1/234", "12:30:15.5", "abc", "SKU-1234", "", " "])(
 "shared formula parser rejects %j", text => expect(coerceScalarToNumeric(text, ctx)).toMatchObject({type: "#VALUE!"}),
);
it.each([["MAD5",5], ["MAD 5",5], ["-MAD5",-5], ["MAD-5",-5], ["(MAD5)",-5], ["MAD(5)",-5],
 ["5 MAD",null], ["5MAD",null], ["mad5",null]] as const)("workbook currency is exact prefix %j",(text,value)=>{
 const result=coerceScalarToNumeric(text,{clock: captureEvaluationClock(now),conversion:resolveValueConversion({...probe,currencySymbol:"MAD"},numberBackend)});
 expect(result).toEqual(value===null?expect.objectContaining({type:"#VALUE!"}):{kind:"number",value});
});
it.each(["M2", "M.", "M,"])("never strips a currency containing digits or separators %s",currencySymbol=>{
 expect(coerceScalarToNumeric(`${currencySymbol}5`,{clock: captureEvaluationClock(now),conversion:resolveValueConversion({...probe,currencySymbol},numberBackend)})).toMatchObject({type:"#VALUE!"});
});
it.each([["$5",5],["€5",5],["12/31/2022",44926],["31/12/2022",null]] as const)(
 "en-US inferred, unprobed mirror %j",(text,value)=>{
 const result=coerceScalarToNumeric(text,{clock: captureEvaluationClock(now),conversion:resolveValueConversion({locale:"en-US"},numberBackend)});
 expect(result).toEqual(value===null?expect.objectContaining({type:"#VALUE!"}):{kind:"number",value});
});
// Rule-derived from number-before-temporal precedence; Excel unprobed.
it.each([["1/234",1234],["1/012/2022",10122022]] as const)(
 "numbers precede temporal parsing with date-separator grouping (rule-derived, unprobed) %s",(text,expected)=>{
 runAuditCase({formula:'A1*1',grid:[[text]],context:{...probe,thousandsSeparator:"/",clock: captureEvaluationClock(now)},expected});
});
it("resolves currency once from core locale settings, including normalized custom settings",()=>{
 expect(resolveValueConversion({locale:"fr-FR",currencySymbol:""},numberBackend).currencySymbol).toBe("€");
 expect(resolveValueConversion({locale:"en-US",currencySymbol:""},numberBackend).currencySymbol).toBe("$");
 expect(resolveValueConversion({locale:"de-DE"},numberBackend).currencySymbol).toBe("$");
 expect(resolveValueConversion({...probe,currencySymbol:"M\nAD"},numberBackend).currencySymbol).toBe("MAD");
});

// A host must capture time. A wall-clock default would make replay depend on read time.
it("requires captured time in the conversion context type",()=>{
 expectTypeOf<import("../../coercion").ValueConversionContext>().toExtend<{clock:import("@msheet/core/temporal").EvaluationClock}>();
 const required: {clock:import("@msheet/core/temporal").EvaluationClock} = ctx satisfies import("../../coercion").ValueConversionContext;
 expect(new Date(required.clock.time).toISOString()).toBe("2026-11-05T12:00:00.000Z");
});
it.each([["1/2/29",47150],["1/2/30",10990]] as const)(
 "formula grammar retains numeric year pivot for %s",(text,value)=>expect(coerceScalarToNumeric(text,ctx)).toEqual({kind:"number",value}));
it.each(["12/31/2022","12-31-2022","31 déc. 2022","February 1, 2022"])(
 "existing dmy temporal grammar rejects %s",text=>expect(coerceScalarToNumeric(text,ctx)).toMatchObject({type:"#VALUE!"}));
it.each([
 ["12/31/2022",44926],["12/31/22",44926],["2022-12-31",44926],["2022/12/31",44926],
 ["31-Dec-2022",44926],["1 Feb 2022",44593],["12/31/2022 14:30",44926.604166666664],
 ["12/31/2022 2:30 PM",44926.604166666664],["14:30",.6041666666666666],
 ["2:30 PM",.6041666666666666],["2:30 AM",.10416666666666667],["13:00:30",.5420138888888889],
 ["2/1/29",47150],["2/1/30",10990],
] as const)("en-US existing-grammar date mirror inferred, unprobed %s",(text,value)=>{
 expect(coerceScalarToNumeric(text,{clock: captureEvaluationClock(now),conversion:resolveValueConversion({locale:"en-US"},numberBackend)})).toEqual({kind:"number",value});
});
it("delegates month-name text with embedded bidi controls to existing core grammar",()=>{
 expect(coerceScalarToNumeric("Dec\u200f-31-2022",ctx)).toEqual({kind:"number",value:44926});
});
it.each([
 ["50%",.5],["2.5%",.025],["2.5 %",.025],["%5",.05],["(5)",-5],["(2.5%)",-.025],["-2.5%",-.025],
 ["1e3",1000],["2.5e-3",.0025],["2.5E3",2500],[".5",.5],["5.",5],
 ["1,234",1234],["1,234.",1234],["1,2345",12345],["12,345,678",12345678],
 ["€5",5],["€ 5",5],["5€",5],["5 €",5],["-€5",-5],["€-5",-5],["(€5)",-5],["€(5)",-5],
] as const)("en-US formula number mirror inferred, unprobed %s",(text,value)=>{
 expect(coerceScalarToNumeric(text,{clock: captureEvaluationClock(now),conversion:resolveValueConversion({locale:"en-US"},numberBackend)})).toEqual({kind:"number",value});
});
it.each([",5","1,23","1,23,456","2,50","£5","¥5"])("en-US invalid mirror inferred, unprobed %s",text=>{
 expect(coerceScalarToNumeric(text,{clock: captureEvaluationClock(now),conversion:resolveValueConversion({locale:"en-US"},numberBackend)})).toMatchObject({type:"#VALUE!"});
});

it.each(["31.12.2022", "1.5.2022"])("loc24 formula grammar rejects dot date %s", text => {
 expect(coerceScalarToNumeric(text,ctx)).toMatchObject({type:"#VALUE!"});
});
