import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase, err, ErrorType, approx} from "../../test-utils/conformity";
const context = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".",
  dateOrderPreference: "dmy" as const, clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
it("implicit formula date-time consumes the full space separator loc27", () => {
  runAuditCase({formula: '"31/12/2022  14:30"+0', context, expected: approx(44926.604166666664, 10)});
});
it.each(["31/12/2022 T14:30", "31/12/2022T14:30"])("implicit formula date-time rejects T separator loc27 %s", text => {
  runAuditCase({formula: `"${text}"+0`, context, expected: err(ErrorType.VALUE)});
});
it("implicit formula time-only serial loc27 15:04:05", () => {
  runAuditCase({formula: '"15:04:05"+0', context, expected: approx(0.6278356481481482, 10)});
});
it.each(["31.12.2022", "1.5.2022"])("formula grammar rejects dot date %s (loc24)", text => {
  runAuditCase({formula: `"${text}"*1`, context, expected: err(ErrorType.VALUE)});
});

it.each([
  ["1/2", 46054], ["1-2", 46054], ["31/12", 46387], ["2-Feb", 46055],
  ["2/2022", 44593], ["2-2022", 44593], ["2/22", 44593], ["2/30", 10990], ["2/99", 36192],
  ["Dec-2022", 44896], ["Feb-2", 37288], ["Feb 2", 37288], ["Feb-30", 10990],
  ["1/2/29", 47150], ["1/2/30", 10990], ["1/2/3", 37653],
  ["12/13", 41609], ["1/13", 41275], ["2-2", 46055],
  ["Feb-0", 36557], ["Feb-00", 36557], ["1/2/0", 36557], ["1/2/00", 36557],
  ["1 Feb 2022", 44593], ["31-Dec-2022", 44926], ["2022/12/31", 44926], ["2022-12-31", 44926],
] as const)("implicit formula date loc25 %s", (text, expected) => {
  runAuditCase({formula: "A1*1", grid: [[text]], context, expected});
});
it.each(["13/13", "1/00", "13/2022", "2022-12", "1/2/123", "31.12.2022", "1.5.2022",
  "February 1, 2022", "31 déc. 2022", "12-31-2022", "29/2", "31/4", "0/2", "32/1", "Feb-123", "2/0000",
  "25:00 PM", "12:30:15.5"])("implicit formula rejection loc25 %s", text => {
  runAuditCase({formula: "A1*1", grid: [[text]], context, expected: err(ErrorType.VALUE)});
});
it.each([
  ["1/2 14:30", 46054 + 14.5/24, "date-time"],
  ["25:00", 25/24, "time"], ["12:30:15,5", 45015.5/86400, "time"],
  ["24:00", 1, "time"], ["23:60", 1, "time"], ["100:00", 100/24, "time"],
  ["30:15,5", 1815.5/86400, "time"], ["1/2 25:00", 46055 + 1/24, "date-time"],
  ["Feb 2 14:30", 37288 + 14.5/24, "date-time"], ["1 Feb 2022 14:30", 44593 + 14.5/24, "date-time"],
  ["31/12/2022 2:30 PM", 44926 + 14.5/24, "date-time"],
] as const)("implicit formula time loc25 %s", (text, expected, _kind) => {
  runAuditCase({formula: "A1*1", grid: [[text]], context, expected: approx(expected)});
});
it.each(["31.12.2022", "1.5.2022"])("en-US dot rejection %s (loc24)", text => {
  runAuditCase({formula: "A1*1", grid: [[text]], context: {...context, locale: "en-US", dateOrderPreference: "mdy"}, expected: err(ErrorType.VALUE)});
});
it.each([["2/1",46054],["12/31",46387],["2/2022",44593],["2/1/3",37653]] as const)(
  "en-US partial-date mirror inferred, unprobed %s", (text, expected) => {
    runAuditCase({formula: "A1*1", grid: [[text]], context: {...context, locale: "en-US", dateOrderPreference: "mdy"}, expected});
});
