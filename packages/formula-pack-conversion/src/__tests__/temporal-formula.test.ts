import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {runAuditCase, err, ErrorType, approx} from "./harness";
const context = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".",
  dateOrderPreference: "dmy" as const, clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))};
it.each([
  ["1/2", 46054], ["1-2", 46054], ["31/12", 46387], ["2-Feb", 46055],
  ["2/2022", 44593], ["2-2022", 44593], ["2/22", 44593], ["2/30", 10990], ["2/99", 36192],
  ["Dec-2022", 44896], ["Feb-2", 37288], ["Feb 2", 37288], ["Feb-30", 10990],
  ["1/2/29", 47150], ["1/2/30", 10990], ["1/2/3", 37653],
  ["12/13", 41609], ["1/13", 41275], ["2-2", 46055],
  ["Feb-0", 36557], ["Feb-00", 36557], ["1/2/0", 36557], ["1/2/00", 36557],
  ["1 Feb 2022", 44593], ["31-Dec-2022", 44926], ["2022/12/31", 44926], ["2022-12-31", 44926],
] as const)("VALUE and DATEVALUE date loc25 %s", (text, expected) => {
  for (const formula of ["VALUE(A1)", "DATEVALUE(A1)"]) runAuditCase({formula, grid: [[text]], context, expected});
});
it.each(["13/13", "1/00", "13/2022", "2022-12", "1/2/123", "31.12.2022", "1.5.2022",
  "February 1, 2022", "31 déc. 2022", "12-31-2022", "29/2", "31/4", "0/2", "32/1", "Feb-123", "2/0000",
  "25:00 PM", "12:30:15.5"])("VALUE and DATEVALUE reject loc25 %s", text => {
  for (const formula of ["VALUE(A1)", "DATEVALUE(A1)"]) runAuditCase({formula, grid: [[text]], context, expected: err(ErrorType.VALUE)});
});
it.each([
  ["1/2 14:30", 46054 + 14.5/24, "date-time"],
  ["25:00", 25/24, "time"], ["12:30:15,5", 45015.5/86400, "time"],
  ["24:00", 1, "time"], ["23:60", 1, "time"], ["100:00", 100/24, "time"],
  ["30:15,5", 1815.5/86400, "time"], ["1/2 25:00", 46055 + 1/24, "date-time"],
  ["Feb 2 14:30", 37288 + 14.5/24, "date-time"], ["1 Feb 2022 14:30", 44593 + 14.5/24, "date-time"],
  ["31/12/2022 2:30 PM", 44926 + 14.5/24, "date-time"],
] as const)("VALUE time loc25 %s", (text, expected, _kind) => {
  runAuditCase({formula: "VALUE(A1)", grid: [[text]], context, expected: approx(expected)});
});
it.each([
  ["12:30:15,5", 45015.5/86400], ["25:00", 1/24], ["1/2 14:30", 14.5/24],
  ["30:15,5", 1815.5/86400], ["24:00", 0], ["23:60", 0], ["100:00", 4/24],
  ["1/2 25:00", 1/24], ["Feb 2 14:30", 14.5/24], ["1 Feb 2022 14:30", 14.5/24],
  ["31/12/2022 2:30 PM", 14.5/24],
] as const)("TIMEVALUE keeps milliseconds and wraps days loc25 %s", (text, expected) => {
  runAuditCase({formula: "TIMEVALUE(A1)", grid: [[text]], context, expected: approx(expected, 12)});
});
it.each(["12:30:15.5", "25:00 PM"])("TIMEVALUE rejects loc25 %s", text => {
  runAuditCase({formula: "TIMEVALUE(A1)", grid: [[text]], context, expected: err(ErrorType.VALUE)});
});
it.each([
  ["25:00", 1], ["1/2 14:30", 46054], ["1/2 25:00", 46055], ["12:30:15,5", 0],
  ["24:00", 1], ["23:60", 1], ["100:00", 4], ["30:15,5", 0],
  ["Feb 2 14:30", 37288], ["1 Feb 2022 14:30", 44593], ["31/12/2022 2:30 PM", 44926],
] as const)("DATEVALUE floors day count loc25 %s", (text, expected) => {
  runAuditCase({formula: "DATEVALUE(A1)", grid: [[text]], context, expected});
});

it("TIMEVALUE rounds to milliseconds loc27", () => {
  runAuditCase({formula: 'TIMEVALUE("12:30:15,1234")*86400', context, expected: approx(45015.123, 8)});
});

it.each(["12:30:15,1236", "31/12/2022 12:30:15,1236"])("TIMEVALUE rounds up to milliseconds loc27 %s", text => {
  runAuditCase({formula: "TIMEVALUE(A1)*86400", grid: [[text]], context, expected: approx(45015.124, 8)});
});
it.each(["13:30 PM", "24:00 AM"])("VALUE rejects AM/PM hours above twelve loc26 %s", text => {
  runAuditCase({formula: "VALUE(A1)", grid: [[text]], context, expected: err(ErrorType.VALUE)});
});
it.each([["12:00 AM", 0], ["12:00 PM", 0.5]] as const)("VALUE accepts AM/PM boundaries loc26 %s", (text, expected) => {
  runAuditCase({formula: "VALUE(A1)", grid: [[text]], context, expected});
});
