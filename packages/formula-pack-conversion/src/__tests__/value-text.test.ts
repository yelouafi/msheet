import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase,err,ErrorType} from "./harness";
const context={locale:"fr-FR",decimalSeparator:",",thousandsSeparator:".",dateOrderPreference:"dmy" as const,currencySymbol:"MAD",clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
const invalid=err(ErrorType.VALUE);
it.each([
 ["50%",.5],["2,5%",.025],["2,5 %",.025],["%5",.05],["(5)",-5],["(2,5%)",-.025],["-2,5%",-.025],
 ["1e3",1000],["2,5e-3",.0025],["2,5E3",2500],[",5",.5],["5,",5],[".5",invalid],
 ["1.234",1234],["1.234,",1234],["1.2345",12345],["12.345.678",12345678],
 ["1.23",invalid],["1.23.456",invalid],["2.50",invalid],["0x10",invalid],["TRUE",invalid],["1/0",invalid],["0/1",invalid],
 ["€5",5],["€ 5",5],["5€",5],["5 €",5],["-€5",-5],["€-5",-5],["(€5)",-5],["€(5)",-5],
 ["MAD5",5],["MAD 5",5],["-MAD5",-5],["5 MAD",invalid],["5MAD",invalid],["$5",invalid],["£5",invalid],["¥5",invalid],["mad5",invalid],
 ["31/12/2022",44926],["31/12/22",44926],["2022-12-31",44926],["2022/12/31",44926],
 ["31-Dec-2022",44926],["1 Feb 2022",44593],["14:30",.6041666666666666],["2:30 PM",.6041666666666666],
 ["2:30 AM",.10416666666666667],["13:00:30",.5420138888888889],
 ["31/12/2022 14:30",44926.604166666664],["31/12/2022 2:30 PM",44926.604166666664],
] as const)("loc21/23 VALUE and implicit conversion agree %j",(text,expected)=>{
 for(const formula of ['VALUE(A1)','A1*1','--A1'])runAuditCase({formula,grid:[[text]],context,expected});
});
// Rule-derived from the probed negative currency forms; positive forms are Excel unprobed.
it.each(["+€5","€+5","+MAD5","MAD+5"])(
 "positive currency signs through VALUE and implicit conversion (rule-derived, unprobed) %s",text=>{
 for(const formula of ['VALUE(A1)','A1*1','--A1'])runAuditCase({formula,grid:[[text]],context,expected:5});
});
it.each(['DATEVALUE("5")','DATEVALUE("€5")','DATEVALUE("50%")','TIMEVALUE("0,5")'])(
 "loc23 temporal-only entry rejects %s",formula=>runAuditCase({formula,context,expected:invalid}));
it.each([['DATEVALUE("31/12/2022")',44926],['DATEVALUE("31/12/2022 14:30")',44926],
 ['TIMEVALUE("31/12/2022 14:30")',.6041666666666666],['TIMEVALUE("2:30 PM")',.6041666666666666]] as const)(
 "temporal-only entry reads existing grammar %s",(formula,expected)=>runAuditCase({formula,context,expected}));
it.each([['VALUE("$5")',5],['VALUE("€5")',5],['VALUE("12/31/2022")',44926],['DATEVALUE("12/31/22")',44926]] as const)(
 "en-US inferred, unprobed %s",(formula,expected)=>runAuditCase({formula,expected}));
