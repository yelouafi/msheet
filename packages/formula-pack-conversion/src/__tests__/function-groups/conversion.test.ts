import {captureEvaluationClock} from "@msheet/core/temporal";
import { describe, it } from "vitest";
import {
  ErrorType,
  approx,
  dateSerial,
  err,
  runAuditCase,
  timeSerial,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const usContext = {
  locale: "en-US",
  dateOrderPreference: "mdy" as const,
  decimalSeparator: ".",
  thousandsSeparator: ",",
};

const fixedToday = new Date(2011, 11, 1, 9, 30, 0);
const fixedNow = new Date(2011, 11, 1, 18, 30, 0);

const dateValuePartsGrid = [[null], [11], [3], [2011]];

const timeGrid = [
  [null, null, null],
  [12, 0, 0],
  [16, 48, 10],
];

const yearGrid = [[null], ["Date"], [dateSerial(2023, 7, 5)], [dateSerial(2025, 7, 5)]];
const monthGrid = [["Date"], [dateSerial(2011, 4, 15)]];
const dayGrid = [["Date"], [dateSerial(2011, 4, 15)]];
const hourGrid = [["Time"], [0.75], [dateSerial(2011, 7, 18, 7, 45)], [dateSerial(2012, 4, 21)]];
const minuteGrid = [["Time"], [timeSerial(12, 45)]];
const secondGrid = [[null], ["Time"], [timeSerial(16, 48, 18)], [timeSerial(16, 48)]];
const weekdayGrid = [["Data"], [dateSerial(2008, 2, 14)]];
const daysGrid = [[null], [dateSerial(2021, 12, 31)], [dateSerial(2021, 1, 1)]];
const days360Grid = [["Dates"], [dateSerial(2011, 1, 1)], [dateSerial(2011, 1, 30)], [dateSerial(2011, 2, 1)], [dateSerial(2011, 12, 31)]];
const edateGrid = [["Date"], [dateSerial(2011, 1, 15)]];
const eomonthGrid = [["Date"], [dateSerial(2011, 1, 1)]];
const workdayGrid = [[null], [dateSerial(2008, 10, 1)], [151], [dateSerial(2008, 11, 26)], [dateSerial(2008, 12, 4)], [dateSerial(2009, 1, 21)]];
const networkdaysGrid = [[null], [dateSerial(2012, 10, 1)], [dateSerial(2013, 3, 1)], [dateSerial(2012, 11, 22)], [dateSerial(2012, 12, 4)], [dateSerial(2013, 1, 21)]];
const yearfracGrid = [["Data"], [dateSerial(2012, 1, 1)], [dateSerial(2012, 7, 30)]];
const weeknumGrid = [["Data"], [dateSerial(2012, 3, 9)]];
const isoWeeknumGrid = [["Date"], [dateSerial(2012, 3, 9)]];

describe("conformity audit: batch 2 conversion (conversion)", () => {
  describe("BASE - Microsoft Support", () => {
      runCases([
        ["converts decimal 7 to binary", { formula: "=BASE(7,2)", expected: "111" }],
        ["converts decimal 100 to hexadecimal", { formula: "=BASE(100,16)", expected: "64" }],
        ["converts decimal 15 to binary with left padding", { formula: "=BASE(15,2,10)", expected: "0000001111" }],
      ]);
    });

  describe("DECIMAL - Microsoft Support", () => {
      runCases([
        ["converts hexadecimal FF to decimal", { formula: '=DECIMAL("FF",16)', expected: 255 }],
        ["converts binary 111 to decimal", { formula: '=DECIMAL(111,2)', expected: 7 }],
        ["converts a base-36 text value to decimal", { formula: '=DECIMAL("zap",36)', expected: 45745 }],
      ]);
    });

  describe("VALUE - Microsoft Support", () => {
      runCases([
        ["parses a currency-formatted text value", { formula: '=VALUE("$1,000")', context: usContext, expected: 1000 }],
        ["subtracts two parsed time strings", { formula: '=VALUE("16:48:00")-VALUE("12:00:00")', context: usContext, expected: approx(0.2, 12) }],
      ]);
    });

  describe("DATEVALUE - Microsoft Support", () => {
      runCases([
        ["parses a numeric date string", { formula: '=DATEVALUE("8/22/2011")', context: usContext, expected: dateSerial(2011, 8, 22) }],
        ["parses a month-name date string", { formula: '=DATEVALUE("22-MAY-2011")', context: usContext, expected: dateSerial(2011, 5, 22) }],
        ["parses a slash-separated year-first date string", { formula: '=DATEVALUE("2011/02/23")', context: usContext, expected: dateSerial(2011, 2, 23) }],
        ["uses the current year for a month-day text string", { formula: '=DATEVALUE("5-JUL")', context: { ...usContext, clock: captureEvaluationClock(new Date(2011, 0, 1, 12, 0, 0)) }, expected: dateSerial(2011, 7, 5) }],
        ["builds a date string from worksheet cells", { formula: '=DATEVALUE(A2&"/"&A3&"/"&A4)', grid: dateValuePartsGrid, context: usContext, expected: dateSerial(2011, 11, 3) }],
        ["returns value error for a day-first date on an mdy system", { formula: '=DATEVALUE("22/6/2000")', context: usContext, expected: err(ErrorType.VALUE) }],
        ["returns value error for numeric input per MS docs (text-only)", { formula: "=DATEVALUE(1)", context: usContext, expected: err(ErrorType.VALUE) }],
      ]);
    });

  describe("TIMEVALUE - Microsoft Support", () => {
      runCases([
        ["parses a time-only string", { formula: '=TIMEVALUE("2:24 AM")', context: usContext, expected: timeSerial(2, 24) }],
        ["ignores the date portion of a date-time string", { formula: '=TIMEVALUE("22-Aug-2011 6:35 AM")', context: usContext, expected: timeSerial(6, 35) }],
      ]);
    });
});
