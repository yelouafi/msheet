import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase} from "./harness";
const context={locale:"fr-FR",decimalSeparator:",",thousandsSeparator:".",dateOrderPreference:"dmy" as const,currencySymbol:"MAD",clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
it.each([
 ['YEAR("31/12/2022")',2022],['YEAR("31/12/22")',2022],['MONTH("31/12/2022")',12],['DAY("31/12/2022")',31],
 ['DAYS("5","1")',4],['DAYS("€5","1")',4],['DATEDIF("1","5","d")',4],['WEEKDAY("5")',5],
 ['MINUTE("0,5")',0],['HOUR("0,5")',12],['SECOND("0,5")',0],['HOUR("50%")',12],['HOUR("MAD5")',0],
 ['DAYS("31/12/2022","30/12/2022")',1],['HOUR("31/12/2022 14:30")',14],
] as const)("loc23 date consumers use full value grammar %s",(formula,expected)=>runAuditCase({formula,expected,context}));
it.each([["2026-12-31T12:00:00Z",46054],["2027-01-01T12:00:00Z",46419]] as const)(
 "partial month name uses evaluation year at %s",(time,expected)=>runAuditCase({formula:'DAYS("1-Feb","0")',context:{...context,clock: captureEvaluationClock(new Date(time))},expected}));
