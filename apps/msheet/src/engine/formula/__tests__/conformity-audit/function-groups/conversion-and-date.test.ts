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

describe("conformity audit: batch 2 conversion and date", () => {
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
      ["uses the current year for a month-day text string", { formula: '=DATEVALUE("5-JUL")', context: { ...usContext, now: new Date(2011, 0, 1, 12, 0, 0) }, expected: dateSerial(2011, 7, 5) }],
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

  describe("DATE - Microsoft Support", () => {
    runCases([
      ["treats year zero as 1900", { formula: "=DATE(0,1,1)", expected: 1 }],
      ["treats years from 0 to 1899 as offsets from 1900", { formula: "=DATE(108,1,2)", expected: dateSerial(2008, 1, 2) }],
      ["preserves Excel's fake 1900 leap day at serial 60", { formula: "=DATE(1900,2,29)", expected: 60 }],
      ["uses four-digit years as-is", { formula: "=DATE(2008,1,2)", expected: dateSerial(2008, 1, 2) }],
      ["rolls overflowing months into the next year", { formula: "=DATE(2008,14,2)", expected: dateSerial(2009, 2, 2) }],
      ["rolls negative months into the prior year", { formula: "=DATE(2008,-3,2)", expected: dateSerial(2007, 9, 2) }],
      ["rolls overflowing days into the next month", { formula: "=DATE(2008,1,35)", expected: dateSerial(2008, 2, 4) }],
      ["rolls negative days into the prior month", { formula: "=DATE(2008,1,-15)", expected: dateSerial(2007, 12, 16) }],
    ]);
  });

  describe("TIME - Microsoft Support", () => {
    runCases([
      ["builds noon from the row-2 example", { formula: "=TIME(A2,B2,C2)", grid: timeGrid, expected: timeSerial(12, 0, 0) }],
      ["builds the row-3 example time", { formula: "=TIME(A3,B3,C3)", grid: timeGrid, expected: timeSerial(16, 48, 10) }],
      ["returns #NUM! when an argument exceeds Excel's documented 32767 limit", { formula: "=TIME(32768,0,0)", expected: err(ErrorType.NUM) }],
    ]);
  });

  describe("TODAY - Microsoft Support", () => {
    runCases([
      ["returns the fixed current date", { formula: "=TODAY()", context: { now: fixedToday }, expected: dateSerial(2011, 12, 1) }],
      ["adds days to the fixed current date", { formula: "=TODAY()+5", context: { now: fixedToday }, expected: dateSerial(2011, 12, 6) }],
      ["returns the day-of-month of the fixed current date", { formula: "=DAY(TODAY())", context: { now: fixedToday }, expected: 1 }],
      ["returns the month of the fixed current date", { formula: "=MONTH(TODAY())", context: { now: fixedToday }, expected: 12 }],
      ["returns the day-count difference to a future date", { formula: '=DATEVALUE("1/1/2030")-TODAY()', context: { ...usContext, now: fixedToday }, expected: dateSerial(2030, 1, 1) - dateSerial(2011, 12, 1) }],
    ]);
  });

  describe("NOW - Microsoft Support", () => {
    runCases([
      ["returns the fixed current date-time", { formula: "=NOW()", context: { now: fixedNow }, expected: approx(dateSerial(2011, 12, 1, 18, 30, 0)) }],
      ["subtracts half a day from the fixed current date-time", { formula: "=NOW()-0.5", context: { now: fixedNow }, expected: approx(dateSerial(2011, 12, 1, 6, 30, 0)) }],
      ["adds seven days to the fixed current date-time", { formula: "=NOW()+7", context: { now: fixedNow }, expected: approx(dateSerial(2011, 12, 8, 18, 30, 0)) }],
      ["subtracts two days and six hours from the fixed current date-time", { formula: "=NOW()-2.25", context: { now: fixedNow }, expected: approx(dateSerial(2011, 11, 29, 12, 30, 0)) }],
    ]);
  });

  describe("YEAR - Microsoft Support", () => {
    runCases([
      ["extracts the year from the A3 example", { formula: "=YEAR(A3)", grid: yearGrid, expected: 2023 }],
      ["extracts the year from the A4 example", { formula: "=YEAR(A4)", grid: yearGrid, expected: 2025 }],
    ]);
  });

  describe("MONTH - Microsoft Support", () => {
    runCases([
      ["extracts the month from the page example", { formula: "=MONTH(A2)", grid: monthGrid, expected: 4 }],
    ]);
  });

  describe("DAY - Microsoft Support", () => {
    runCases([
      ["extracts the day from the page example", { formula: "=DAY(A2)", grid: dayGrid, expected: 15 }],
    ]);
  });

  describe("HOUR - Microsoft Support", () => {
    runCases([
      ["extracts the hour from a fractional-day value", { formula: "=HOUR(A2)", grid: hourGrid, expected: 18 }],
      ["extracts the hour from a date-time value", { formula: "=HOUR(A3)", grid: hourGrid, expected: 7 }],
      ["returns zero for a date with no time component", { formula: "=HOUR(A4)", grid: hourGrid, expected: 0 }],
      ["accepts a quoted time string", { formula: '=HOUR("6:45 PM")', context: usContext, expected: 18 }],
    ]);
  });

  describe("MINUTE - Microsoft Support", () => {
    runCases([
      ["extracts the minute portion of the example time", { formula: "=MINUTE(A2)", grid: minuteGrid, expected: 45 }],
      ["accepts a quoted time string", { formula: '=MINUTE("6:45 PM")', context: usContext, expected: 45 }],
    ]);
  });

  describe("SECOND - Microsoft Support", () => {
    runCases([
      ["extracts explicit seconds from the first example", { formula: "=SECOND(A3)", grid: secondGrid, expected: 18 }],
      ["returns zero seconds when none are specified", { formula: "=SECOND(A4)", grid: secondGrid, expected: 0 }],
      ["accepts a quoted time string", { formula: '=SECOND("6:45:18 PM")', context: usContext, expected: 18 }],
    ]);
  });

  describe("WEEKDAY - Microsoft Support", () => {
    runCases([
      ["uses the default Sunday-first numbering", { formula: "=WEEKDAY(A2)", grid: weekdayGrid, expected: 5 }],
      ["uses Monday-first numbering with return type 2", { formula: "=WEEKDAY(A2,2)", grid: weekdayGrid, expected: 4 }],
      ["uses zero-based Monday-first numbering with return type 3", { formula: "=WEEKDAY(A2,3)", grid: weekdayGrid, expected: 3 }],
      ["returns num error for an invalid return type per MS docs", { formula: "=WEEKDAY(DATE(2024,1,1),4)", expected: err(ErrorType.NUM) }],
    ]);
  });

  describe("DAYS - Microsoft Support", () => {
    runCases([
      ["computes the day difference from text dates", { formula: '=DAYS("15-MAR-2021","1-FEB-2021")', context: usContext, expected: 42 }],
      ["computes the day difference from worksheet dates", { formula: "=DAYS(A2,A3)", grid: daysGrid, expected: 364 }],
    ]);
  });

  describe("DAYS360 - Microsoft Support", () => {
    runCases([
      ["computes 30/360 days between January 30 and February 1", { formula: "=DAYS360(A3,A4)", grid: days360Grid, expected: 1 }],
      ["computes 30/360 days across the full year example", { formula: "=DAYS360(A2,A5)", grid: days360Grid, expected: 360 }],
      ["computes 30/360 days from January 1 to February 1", { formula: "=DAYS360(A2,A4)", grid: days360Grid, expected: 30 }],
    ]);
  });

  describe("DATEDIF - Microsoft Support", () => {
    runCases([
      ["returns complete years between the example dates", { formula: '=DATEDIF(A1,B1,"Y")', cells: { "0,0": dateSerial(2001, 1, 1), "0,1": dateSerial(2003, 1, 1) }, expected: 2 }],
      ["returns total days between the example dates", { formula: '=DATEDIF(A1,B1,"D")', cells: { "0,0": dateSerial(2001, 6, 1), "0,1": dateSerial(2002, 8, 15) }, expected: 440 }],
      ["returns year-ignored day difference for the example dates", { formula: '=DATEDIF(A1,B1,"YD")', cells: { "0,0": dateSerial(2001, 6, 1), "0,1": dateSerial(2002, 8, 15) }, expected: 75 }],
      ["accepts text dates as documented", { formula: '=DATEDIF("1/1/2001","1/1/2003","Y")', context: usContext, expected: 2 }],
      [
        'returns day-of-month difference for a clean "MD" cross-month case',
        {
          formula: '=DATEDIF(DATE(2024,1,1),DATE(2024,3,15),"MD")',
          expected: 14,
        },
      ],
    ]);
  });

  describe("EDATE - Microsoft Support", () => {
    runCases([
      ["moves one month forward from the example date", { formula: "=EDATE(A2,1)", grid: edateGrid, expected: dateSerial(2011, 2, 15) }],
      ["moves one month backward from the example date", { formula: "=EDATE(A2,-1)", grid: edateGrid, expected: dateSerial(2010, 12, 15) }],
      ["moves two months forward from the example date", { formula: "=EDATE(A2,2)", grid: edateGrid, expected: dateSerial(2011, 3, 15) }],
    ]);
  });

  describe("EOMONTH - Microsoft Support", () => {
    runCases([
      ["returns the month-end one month after the example date", { formula: "=EOMONTH(A2,1)", grid: eomonthGrid, expected: dateSerial(2011, 2, 28) }],
      ["returns the month-end three months before the example date", { formula: "=EOMONTH(A2,-3)", grid: eomonthGrid, expected: dateSerial(2010, 10, 31) }],
    ]);
  });

  describe("WORKDAY - Microsoft Support", () => {
    runCases([
      ["counts forward without holiday exclusions", { formula: "=WORKDAY(A2,A3)", grid: workdayGrid, expected: dateSerial(2009, 4, 30) }],
      ["counts forward while excluding the holiday range", { formula: "=WORKDAY(A2,A3,A4:A6)", grid: workdayGrid, expected: dateSerial(2009, 5, 5) }],
    ]);
  });

  describe("WORKDAY.INTL - Microsoft Support", () => {
    runCases([
      ["returns num error for weekend code 0", { formula: "=WORKDAY.INTL(DATE(2012,1,1),30,0)", expected: err(ErrorType.NUM) }],
      ["returns the serial result for weekend code 11", { formula: "=WORKDAY.INTL(DATE(2012,1,1),90,11)", expected: 41013 }],
      ["returns the underlying serial from the TEXT-wrapped example", { formula: "=WORKDAY.INTL(DATE(2012,1,1),30,17)", expected: 40944 }],
    ]);
  });

  describe("NETWORKDAYS - Microsoft Support", () => {
    runCases([
      ["counts workdays without holiday exclusions", { formula: "=NETWORKDAYS(A2,A3)", grid: networkdaysGrid, expected: 110 }],
      ["counts workdays excluding a single holiday", { formula: "=NETWORKDAYS(A2,A3,A4)", grid: networkdaysGrid, expected: 109 }],
      ["counts workdays excluding the full holiday range", { formula: "=NETWORKDAYS(A2,A3,A4:A6)", grid: networkdaysGrid, expected: 107 }],
    ]);
  });

  describe("NETWORKDAYS.INTL - Microsoft Support", () => {
    runCases([
      ["counts default-weekend workdays in January 2006", { formula: "=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))", expected: 22 }],
      ["returns a negative count when the end date is earlier", { formula: "=NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))", expected: -21 }],
      [
        "counts workdays with Friday-Saturday weekends and inline holidays",
        {
          formula: "=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,B1:B2)",
          cells: { "0,1": dateSerial(2006, 1, 2), "1,1": dateSerial(2006, 1, 16) },
          context: usContext,
          expected: 22,
        },
      ],
      [
        "counts workdays with a weekend mask and inline holidays",
        {
          formula: '=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001",B1:B2)',
          cells: { "0,1": dateSerial(2006, 1, 2), "1,1": dateSerial(2006, 1, 16) },
          context: usContext,
          expected: 20,
        },
      ],
      ["returns zero when every day of the week is marked as a weekend", { formula: '=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),"1111111")', expected: 0 }],
      [
        "array-constant holiday literal is unsupported by the tokenizer",
        {
          formula: '=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),1,{"2006/1/2"})',
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });

  describe("YEARFRAC - Microsoft Support", () => {
    runCases([
      ["computes the default 30/360 basis example", { formula: "=YEARFRAC(A2,A3)", grid: yearfracGrid, expected: approx(0.58055556, 8) }],
      ["computes the Actual/Actual basis example", { formula: "=YEARFRAC(A2,A3,1)", grid: yearfracGrid, expected: approx(0.57650273, 8) }],
      ["computes the Actual/360 basis example", { formula: "=YEARFRAC(A2,A3,2)", grid: yearfracGrid, expected: approx(0.58611111, 8) }],
      ["computes the Actual/365 basis example", { formula: "=YEARFRAC(A2,A3,3)", grid: yearfracGrid, expected: approx(0.57808219, 8) }],
    ]);
  });

  describe("WEEKNUM - Microsoft Support", () => {
    runCases([
      ["returns the default Sunday-based week number", { formula: "=WEEKNUM(A2)", grid: weeknumGrid, expected: 10 }],
      ["returns the Monday-based week number", { formula: "=WEEKNUM(A2,2)", grid: weeknumGrid, expected: 11 }],
    ]);
  });

  describe("ISOWEEKNUM - Microsoft Support", () => {
    runCases([
      ["returns the ISO week number for the page example", { formula: "=ISOWEEKNUM(A2)", grid: isoWeeknumGrid, expected: 10 }],
    ]);
  });

  describe("EPOCHTODATE - Google Sheets baseline (non-Excel)", () => {
    runCases([
      ["converts a Unix-seconds epoch to a serial date", { formula: "=EPOCHTODATE(1609459200,1)", expected: dateSerial(2021, 1, 1), conformityTarget: "google-baseline" }],
      ["converts milliseconds when unit=2", { formula: "=EPOCHTODATE(1609459200000,2)", expected: dateSerial(2021, 1, 1), conformityTarget: "google-baseline" }],
      ["rejects negative epoch values", { formula: "=EPOCHTODATE(-1,1)", expected: err(ErrorType.NUM), conformityTarget: "google-baseline" }],
    ]);
  });
});
