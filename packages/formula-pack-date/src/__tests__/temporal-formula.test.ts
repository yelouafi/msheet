import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";
const context = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".",
  dateOrderPreference: "dmy" as const, clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
it.each([
  ["1/2",2026], ["1-2",2026], ["31/12",2026], ["2-Feb",2026],
  ["2/2022",2022], ["2-2022",2022], ["2/22",2022], ["2/30",1930], ["2/99",1999],
  ["Dec-2022",2022], ["Feb-2",2002], ["Feb 2",2002], ["Feb-30",1930],
  ["1/2/29",2029], ["1/2/30",1930], ["1/2/3",2003],
  ["12/13",2013], ["1/13",2013], ["2-2",2026],
  ["Feb-0",2000], ["Feb-00",2000], ["1/2/0",2000], ["1/2/00",2000],
  ["1 Feb 2022",2022], ["31-Dec-2022",2022], ["2022/12/31",2022], ["2022-12-31",2022],
  ["1/2 14:30",2026], ["1/2 25:00",2026], ["Feb 2 14:30",2002],
  ["1 Feb 2022 14:30",2022], ["31/12/2022 2:30 PM",2022],
] as const)("YEAR uses formula date grammar loc25 %s", (text, expected) => {
  runAuditCase({formula: "YEAR(A1)", grid: [[text]], context, expected});
});
it.each([
  ['YEAR("31/12/2022 23:59:59,5")', 2023],
  ['DAY("31/12/2022 23:59:59,5")', 1],
  ["YEAR(44926.99999999)", 2023],
  ["DAY(44926.999999)", 1],
  ["HOUR(44926.999999)", 0],
  ['SECOND("23:59:59,5")', 0],
] as const)("date/time parts round across midnight loc26 %s", (formula, expected) => {
  runAuditCase({formula, context, expected});
});
it.each(["13/13", "1/00", "13/2022", "2022-12", "1/2/123", "31.12.2022", "1.5.2022",
  "February 1, 2022", "31 déc. 2022", "12-31-2022", "29/2", "31/4", "0/2", "32/1", "Feb-123", "2/0000",
  "25:00 PM", "12:30:15.5"])("YEAR rejects formula-invalid text loc25 %s", text => {
  runAuditCase({formula: "YEAR(A1)", grid: [[text]], context, expected: err(ErrorType.VALUE)});
});

it.each([
  ["TODAY()", -480, 46387], ["TODAY()", 60, 46388],
  ["NOW()", -480, 46387.6875], ["NOW()", 60, 46388.0625],
] as const)("%s follows captured offset %i at whole-second precision", (formula, timeZoneOffsetMinutes, expected) => {
  runAuditCase({formula, context: {...context, clock: {time: 1798763400999, timeZoneOffsetMinutes}}, expected});
});
