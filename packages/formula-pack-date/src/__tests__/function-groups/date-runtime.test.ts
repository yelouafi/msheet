import {captureEvaluationClock} from "@msheet/core/temporal";
import { expect, describe, it } from "vitest";
import {
  addCalendarMonths,
  buildCalendarDate,
  differenceInSerialDays,
  endOfCalendarMonth,
  getCalendarDate,
  getEuropeanThirty360DayCount,
  getUsThirty360DayCount,
} from "@msheet/formula/date-runtime";
import {
  ErrorType,
  approx,
  dateSerial,
  err,
  matrix,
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

const EXCEL_1900_MONTH_START_SERIALS = [1, 32, 61, 92, 122, 153, 183, 214, 245, 275, 306, 336];

describe("shared Excel calendar records", () => {
  it.each([
    [0, {serial: 0, year: 1900, month: 1, day: 0}],
    [1, {serial: 1, year: 1900, month: 1, day: 1}],
    [60, {serial: 60, year: 1900, month: 2, day: 29}],
    [61, {serial: 61, year: 1900, month: 3, day: 1}],
    [-1, {serial: -1, year: 1899, month: 12, day: 30}],
    [-0.5, {serial: -0, year: 1900, month: 1, day: 0}],
  ] as const)("derives whole-serial fields for %s", (serial, expected) => {
    expect(getCalendarDate(serial)).toEqual(expected);
  });

  it("re-derives fields after Excel overflow and real-calendar clamping", () => {
    expect(buildCalendarDate(1900, 3, 0)).toEqual({serial: 60, year: 1900, month: 2, day: 29});
    expect(buildCalendarDate(1900, 2, 30)).toEqual({serial: 61, year: 1900, month: 3, day: 1});
    const start = getCalendarDate(60);
    expect(addCalendarMonths(start, 12)).toEqual({serial: 425, year: 1901, month: 2, day: 28});
    expect(endOfCalendarMonth(start, 0)).toEqual({serial: 59, year: 1900, month: 2, day: 28});
    expect(start).toEqual({serial: 60, year: 1900, month: 2, day: 29});
  });

  it("shares serial counts and explicit February conventions across packs", () => {
    expect(differenceInSerialDays(getCalendarDate(1), getCalendarDate(61))).toBe(60);
    expect(getUsThirty360DayCount(getCalendarDate(59), getCalendarDate(61), "excel")).toBe(3);
    expect(getUsThirty360DayCount(getCalendarDate(59), getCalendarDate(61), "real")).toBe(1);
    expect(getEuropeanThirty360DayCount(getCalendarDate(0), getCalendarDate(61))).toBe(61);
  });
});

describe("date runtime regression coverage", () => {
  describe("scalar helpers", () => {
    runCases([
      ["evaluates core scalar date and time helpers", {
        formula: "=DATE(2024,1,2)+YEAR(DATE(2024,1,2))+MONTH(DATE(2024,1,2))+DAY(DATE(2024,1,2))",
        expected: dateSerial(2024, 1, 2) + 2027,
      }],
      ["normalizes overflowing times and rejects values beyond Excel's limit", {
        formula: "=TIME(27,4,5)",
        expected: approx(timeSerial(3, 4, 5)),
      }],
      ["returns #NUM! for time arguments beyond 32767", {
        formula: "=TIME(32768,0,0)",
        expected: err(ErrorType.NUM),
      }],
      ["uses the evaluation clock for TODAY and NOW", {
        formula: "=TODAY()+NOW()-TODAY()",
        context: { clock: captureEvaluationClock(new Date(2024, 0, 2, 15, 4, 5)) },
        expected: approx(dateSerial(2024, 1, 2, 15, 4, 5)),
      }],
      ["supports localized French TODAY and NOW aliases", {
        formula: "=AUJOURDHUI()+MAINTENANT()-AUJOURDHUI()",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: ",", clock: captureEvaluationClock(new Date(2024, 0, 2, 15, 4, 5)) },
        expected: approx(dateSerial(2024, 1, 2, 15, 4, 5)),
      }],
      ["extracts time parts and weekday variants", {
        formula: "=HOUR(DATE(2024,1,1)+TIME(13,4,5))+MINUTE(DATE(2024,1,1)+TIME(13,4,5))+SECOND(DATE(2024,1,1)+TIME(13,4,5))+WEEKDAY(DATE(2024,1,1))+WEEKDAY(DATE(2024,1,1),2)+WEEKDAY(DATE(2024,1,1),3)",
        expected: 25,
      }],
      ["evaluates scalar date expansion helpers", {
        formula: '=DAYS(DATE(2024,1,10),DATE(2024,1,1))+EDATE(DATE(2024,1,31),1)+EOMONTH(DATE(2024,1,15),1)+DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"Y")+DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"M")+DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"D")+DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YM")+DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"MD")+DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YD")+WEEKNUM(DATE(2021,1,1))+WEEKNUM(DATE(2021,1,1),21)+ISOWEEKNUM(DATE(2021,1,1))',
        expected: dateSerial(2024, 2, 29) + dateSerial(2024, 2, 29) + 662,
      }],
      ["supports localized French scalar date helpers", {
        formula: "=JOURS(DATE(2024;1;10);DATE(2024;1;1))+MOIS.DECALER(DATE(2024;1;31);1)+FIN.MOIS(DATE(2024;1;15);1)+NO.SEMAINE(DATE(2021;1;1);21)+NO.SEMAINE.ISO(DATE(2021;1;1))",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: dateSerial(2024, 2, 29) + dateSerial(2024, 2, 29) + 115,
      }],
      ["evaluates business-date helpers with holiday ranges and YEARFRAC bases", {
        formula: "=WORKDAY(DATE(2024,1,1),5,B1:B2)+WORKDAY(DATE(2024,1,10),-5,B1:B2)+NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,10),B1:B2)+NETWORKDAYS(DATE(2024,1,10),DATE(2024,1,1),B1:B2)+YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))+YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)+YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3)+YEARFRAC(DATE(2024,1,31),DATE(2024,2,29),4)",
        cells: {
          "0,1": dateSerial(2024, 1, 3),
          "1,1": dateSerial(2024, 1, 8),
        },
        expected: approx(dateSerial(2024, 1, 10) + dateSerial(2024, 1, 1) + 1.8156960352, 8),
      }],
      ["supports localized French business-date helpers", {
        formula: "=SERIE.JOUR.OUVRE(DATE(2024;1;1);5;B1:B2)+NB.JOURS.OUVRES(DATE(2024;1;1);DATE(2024;1;10);B1:B2)+FRACTION.ANNEE(DATE(2012;1;1);DATE(2012;7;30);1)",
        cells: {
          "0,1": dateSerial(2024, 1, 3),
          "1,1": dateSerial(2024, 1, 8),
        },
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: approx(dateSerial(2024, 1, 10) + 6.5765027322, 8),
      }],
      ["evaluates DAYS360, INTL business-date helpers, and EPOCHTODATE", {
        formula: '=DAYS360(DATE(2011,1,1),DATE(2011,12,31))+DAYS360(DATE(2024,1,31),DATE(2024,2,29),1)+WORKDAY.INTL(DATE(2024,1,1),5,11,B1:B2)+NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),"0000011",B1:B2)+NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),11,B1:B2)+EPOCHTODATE(0,2)+EPOCHTODATE(1655906710)+EPOCHTODATE(1655906568893,2)+EPOCHTODATE(1656356678000410,3)',
        cells: {
          "0,1": dateSerial(2024, 1, 3),
          "1,1": dateSerial(2024, 1, 8),
        },
        expected: approx(
          402
          + dateSerial(2024, 1, 9)
          + dateSerial(1970, 1, 1)
          + dateSerial(2022, 6, 22, 14, 5, 10)
          + dateSerial(2022, 6, 22, 14, 2, 48.893)
          + dateSerial(2022, 6, 27, 19, 4, 38),
          8,
        ),
      }],
      ["supports localized French DAYS360, INTL business-date helpers, and EPOCHTODATE", {
        formula: '=JOURS360(DATE(2011;1;1);DATE(2011;12;31))+SERIE.JOUR.OUVRE.INTL(DATE(2024;1;1);5;11;B1:B2)+NB.JOURS.OUVRES.INTL(DATE(2024;1;1);DATE(2024;1;10);"0000011";B1:B2)+EPOCHTODATE(0;2)',
        cells: {
          "0,1": dateSerial(2024, 1, 3),
          "1,1": dateSerial(2024, 1, 8),
        },
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: dateSerial(2024, 1, 9) + dateSerial(1970, 1, 1) + 366,
      }],
      ["returns #NUM! for reversed DATEDIF ranges", {
        formula: '=DATEDIF(DATE(2024,2,1),DATE(2024,1,1),"D")',
        expected: err(ErrorType.NUM),
      }],
      ["returns #NUM! for invalid WEEKNUM return types", {
        formula: "=WEEKNUM(DATE(2024,1,1),99)",
        expected: err(ErrorType.NUM),
      }],
      ["returns #NUM! for invalid YEARFRAC bases", {
        formula: "=YEARFRAC(DATE(2024,1,1),DATE(2024,1,10),9)",
        expected: err(ErrorType.NUM),
      }],
      ["returns #NUM! for invalid WORKDAY.INTL weekend codes", {
        formula: "=WORKDAY.INTL(DATE(2024,1,1),5,0)",
        expected: err(ErrorType.NUM),
      }],
      ["returns zero when every day is marked as a NETWORKDAYS.INTL weekend", {
        formula: '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),"1111111")',
        expected: 0,
      }],
      ["returns #NUM! for negative epochs", {
        formula: "=EPOCHTODATE(-1)",
        expected: err(ErrorType.NUM),
      }],
      ["returns #NUM! for invalid EPOCHTODATE units", {
        formula: "=EPOCHTODATE(1,9)",
        expected: err(ErrorType.NUM),
      }],
    ]);

    it("matches an independent oracle across canonical 1900 month/day overflow", () => {
      const mismatches: string[] = [];
      const dayMax = 400;

      outer: for (let month = 1; month <= 12; month += 1) {
        const monthStartSerial = EXCEL_1900_MONTH_START_SERIALS[month - 1];
        const dayMin = 2 - monthStartSerial;
        for (let day = dayMin; day <= dayMax; day += 1) {
          const expected = monthStartSerial + day - 1;
          try {
            runAuditCase({
              formula: `=DATE(1900,${month},${day})`,
              expected,
            });
          } catch (error) {
            const message = error instanceof Error ? error.message : String(error);
            mismatches.push(`DATE(1900,${month},${day}) expected ${expected}: ${message}`);
            if (mismatches.length >= 10) {
              break outer;
            }
          }
        }
      }

      expect(mismatches).toEqual([]);
    });
  });

  describe("array lifting", () => {
    runCases([
      ["lifts unary date helpers over arrays", {
        formula: "=YEAR(A1:A3)+MONTH(A1:A3)+DAY(A1:A3)",
        cells: {
          "0,0": dateSerial(2024, 1, 2),
          "1,0": dateSerial(2025, 12, 31),
          "2,0": dateSerial(2026, 7, 4),
        },
        expected: matrix([[2027], [2068], [2037]]),
      }],
      ["lifts date helpers over arrays while keeping holiday ranges aggregate", {
        formula: "=DATE(A1:A3,B1:B3,C1:C3)",
        cells: {
          "0,0": 2024,
          "1,0": 2024,
          "2,0": -1,
          "0,1": 1,
          "1,1": 2,
          "2,1": 1,
          "0,2": 2,
          "1,2": 29,
          "2,2": 1,
        },
        expected: matrix([[dateSerial(2024, 1, 2)], [dateSerial(2024, 2, 29)], [err(ErrorType.NUM)]]),
      }],
      ["lifts time-part helpers over arrays and preserves per-cell parse errors", {
        formula: "=HOUR(A1:A3)",
        cells: {
          "0,0": "2024-01-02 13:04:05",
          "1,0": "2024-01-03 00:30:00",
          "2,0": "bad",
        },
        expected: matrix([[13], [0], [err(ErrorType.VALUE)]]),
      }],
      ["lifts date selectors over arrays", {
        formula: "=WEEKDAY(A1:A3,B1:B3)+WEEKNUM(A1:A3)",
        cells: {
          "0,0": dateSerial(2024, 1, 1),
          "1,0": dateSerial(2024, 1, 2),
          "2,0": dateSerial(2024, 1, 3),
          "0,1": 1,
          "1,1": 2,
          "2,1": 3,
        },
        expected: matrix([[3], [3], [3]]),
      }],
      ["lifts date difference helpers over arrays", {
        formula: "=DAYS(A1:A3,B1:B3)",
        cells: {
          "0,0": dateSerial(2024, 1, 10),
          "1,0": dateSerial(2024, 1, 15),
          "2,0": dateSerial(2024, 1, 20),
          "0,1": dateSerial(2024, 1, 1),
          "1,1": dateSerial(2024, 1, 10),
          "2,1": dateSerial(2024, 1, 18),
        },
        expected: matrix([[9], [5], [2]]),
      }],
      ["lifts month-end helpers over arrays", {
        formula: "=EOMONTH(A1:A3,B1:B3)",
        cells: {
          "0,0": dateSerial(2024, 1, 31),
          "1,0": dateSerial(2024, 1, 15),
          "2,0": dateSerial(2024, 1, 15),
          "0,1": 1,
          "1,1": -1,
          "2,1": 1,
        },
        expected: matrix([[dateSerial(2024, 2, 29)], [dateSerial(2023, 12, 31)], [dateSerial(2024, 2, 29)]]),
      }],
      ["lifts WORKDAY.INTL over arrays while keeping holiday ranges aggregate", {
        formula: "=WORKDAY.INTL(A1:A3,B1:B3,C1:C3,D1:D2)",
        cells: {
          "0,0": dateSerial(2024, 1, 1),
          "1,0": dateSerial(2024, 1, 10),
          "2,0": dateSerial(2024, 1, 1),
          "0,1": 5,
          "1,1": -5,
          "2,1": 5,
          "0,2": 1,
          "1,2": 11,
          "2,2": "0000011",
          "0,3": dateSerial(2024, 1, 3),
          "1,3": dateSerial(2024, 1, 8),
        },
        expected: matrix([[dateSerial(2024, 1, 10)], [dateSerial(2024, 1, 2)], [dateSerial(2024, 1, 10)]]),
      }],
      ["lifts YEARFRAC over arrays", {
        formula: "=YEARFRAC(A1:A3,B1:B3,C1:C3)",
        cells: {
          "0,0": dateSerial(2012, 1, 1),
          "1,0": dateSerial(2024, 1, 1),
          "2,0": dateSerial(2024, 1, 31),
          "0,1": dateSerial(2012, 7, 30),
          "1,1": dateSerial(2024, 1, 10),
          "2,1": dateSerial(2024, 2, 29),
          "0,2": 0,
          "1,2": 1,
          "2,2": 4,
        },
        expected: matrix([[approx(0.5805555556, 10)], [approx(9 / 366, 10)], [approx(29 / 360, 10)]]),
      }],
      ["lifts EPOCHTODATE over arrays", {
        formula: "=EPOCHTODATE(A1:A3,B1:B3)",
        cells: {
          "0,0": 0,
          "1,0": 1655906710,
          "2,0": 1655906568893,
          "0,1": 2,
          "1,1": 1,
          "2,1": 2,
        },
        expected: matrix([
          [dateSerial(1970, 1, 1)],
          [approx(dateSerial(2022, 6, 22, 14, 5, 10), 10)],
          [approx(dateSerial(2022, 6, 22, 14, 2, 48.893), 10)],
        ]),
      }],
      ["returns #VALUE! for mismatched lifted DATE shapes", {
        formula: "=DATE(A1:A3,B1:B2,1)",
        cells: { "0,0": 1, "1,0": 2, "2,0": 3, "0,1": 1, "1,1": 2 },
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });
});
