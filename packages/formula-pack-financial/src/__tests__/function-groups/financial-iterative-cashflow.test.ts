import { describe, it } from "vitest";
import { approx, dateSerial, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 34 financial iterative cashflow", () => {
  runCases([
    // ---------- RATE ----------
    [
      "RATE solves the periodic rate for a level-payment annuity",
      {
        formula: "=RATE(4*12,-200,8000)",
        expected: approx(0.00770147, 8),
      },
    ],
    [
      "RATE returns 0 when pmt and pv satisfy the zero-rate identity",
      {
        formula: "=RATE(10,-100,1000)",
        expected: approx(0, 7),
      },
    ],
    [
      "RATE allows default fv and type before guess",
      {
        formula: "=RATE(10,-100,1000,,,0.1)",
        expected: approx(0, 7),
      },
    ],
    [
      "RATE rejects a type outside {0,1} with #NUM!",
      {
        formula: "=RATE(48,-200,8000,0,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "RATE rejects a non-positive nper with #NUM!",
      {
        formula: "=RATE(0,-200,8000)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "RATE returns #NUM! when the solver cannot converge on a same-sign schedule",
      {
        formula: "=RATE(3,100,100,100,0,0.1)",
        expected: err(ErrorType.NUM),
      },
    ],

    // ---------- IRR ----------
    [
      "IRR returns the internal rate of return for a typical investment",
      {
        formula: "=IRR(A1:A6)",
        grid: [[-70000], [12000], [15000], [18000], [21000], [26000]],
        expected: approx(0.0866309, 7),
      },
    ],
    [
      "IRR honors an explicit guess argument and converges to the same root",
      {
        formula: "=IRR(A1:A6,0.1)",
        grid: [[-70000], [12000], [15000], [18000], [21000], [26000]],
        expected: approx(0.0866309, 7),
      },
    ],
    [
      "IRR rejects an all-positive cashflow series with #NUM!",
      {
        formula: "=IRR(A1:A3)",
        grid: [[100], [200], [300]],
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IRR rejects an all-negative cashflow series with #NUM!",
      {
        formula: "=IRR(A1:A3)",
        grid: [[-100], [-200], [-300]],
        expected: err(ErrorType.NUM),
      },
    ],

    // ---------- MIRR ----------
    [
      "MIRR returns the modified IRR for the Excel vendor example",
      {
        formula: "=MIRR(A1:A6,0.10,0.12)",
        grid: [[-120000], [39000], [30000], [21000], [37000], [46000]],
        expected: approx(0.126094, 6),
      },
    ],
    [
      "MIRR with equal finance and reinvest rates differs from IRR",
      {
        formula: "=MIRR(A1:A4,0.10,0.10)",
        grid: [[-100], [50], [50], [50]],
        expected: approx(0.18285815, 8),
      },
    ],
    [
      "MIRR rejects an all-positive cashflow series with #DIV/0!",
      {
        formula: "=MIRR(A1:A3,0.10,0.12)",
        grid: [[100], [200], [300]],
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "MIRR rejects an all-negative cashflow series with #DIV/0!",
      {
        formula: "=MIRR(A1:A3,0.10,0.12)",
        grid: [[-100], [-200], [-300]],
        expected: err(ErrorType.DIV0),
      },
    ],

    // ---------- XNPV ----------
    [
      "XNPV discounts irregular cashflows on a 365-day basis",
      {
        formula: "=XNPV(0.09,A1:A5,B1:B5)",
        cells: {
          "0,0": -10000,
          "1,0": 2750,
          "2,0": 4250,
          "3,0": 3250,
          "4,0": 2750,
          "0,1": dateSerial(2008, 1, 1),
          "1,1": dateSerial(2008, 3, 1),
          "2,1": dateSerial(2008, 10, 30),
          "3,1": dateSerial(2009, 2, 15),
          "4,1": dateSerial(2009, 4, 1),
        },
        expected: approx(2086.65, 2),
      },
    ],
    [
      "XNPV rejects mismatched values/dates lengths with #NUM!",
      {
        formula: "=XNPV(0.05,A1:A3,B1:B2)",
        cells: {
          "0,0": -100,
          "1,0": 50,
          "2,0": 50,
          "0,1": dateSerial(2020, 1, 1),
          "1,1": dateSerial(2020, 7, 1),
        },
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "XNPV rejects a date earlier than the first date with #NUM!",
      {
        formula: "=XNPV(0.05,A1:A2,B1:B2)",
        cells: {
          "0,0": -100,
          "1,0": 110,
          "0,1": dateSerial(2020, 6, 1),
          "1,1": dateSerial(2020, 1, 1),
        },
        expected: err(ErrorType.NUM),
      },
    ],

    // ---------- XIRR ----------
    [
      "XIRR returns the irregular-cashflow IRR for the Excel vendor example",
      {
        formula: "=XIRR(A1:A5,B1:B5)",
        cells: {
          "0,0": -10000,
          "1,0": 2750,
          "2,0": 4250,
          "3,0": 3250,
          "4,0": 2750,
          "0,1": dateSerial(2008, 1, 1),
          "1,1": dateSerial(2008, 3, 1),
          "2,1": dateSerial(2008, 10, 30),
          "3,1": dateSerial(2009, 2, 15),
          "4,1": dateSerial(2009, 4, 1),
        },
        expected: approx(0.373363, 6),
      },
    ],
    [
      "XIRR rejects an all-positive series with #NUM!",
      {
        formula: "=XIRR(A1:A2,B1:B2)",
        cells: {
          "0,0": 100,
          "1,0": 200,
          "0,1": dateSerial(2020, 1, 1),
          "1,1": dateSerial(2021, 1, 1),
        },
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "XIRR rejects a date earlier than the first date with #NUM!",
      {
        formula: "=XIRR(A1:A2,B1:B2)",
        cells: {
          "0,0": -100,
          "1,0": 110,
          "0,1": dateSerial(2020, 6, 1),
          "1,1": dateSerial(2020, 1, 1),
        },
        expected: err(ErrorType.NUM),
      },
    ],

    // ---------- CUMIPMT ----------
    [
      "CUMIPMT returns cumulative interest for year 2 of a 30-year mortgage",
      {
        formula: "=CUMIPMT(0.09/12,30*12,125000,13,24,0)",
        expected: approx(-11135.23, 2),
      },
    ],
    [
      "CUMIPMT rejects start_period > end_period with #NUM!",
      {
        formula: "=CUMIPMT(0.05/12,120,10000,10,5,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CUMIPMT rejects an invalid type with #NUM!",
      {
        formula: "=CUMIPMT(0.05/12,120,10000,1,12,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CUMIPMT rejects a non-positive rate with #NUM!",
      {
        formula: "=CUMIPMT(0,120,10000,1,12,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CUMIPMT rejects end_period > nper with #NUM!",
      {
        formula: "=CUMIPMT(0.05/12,12,10000,1,24,0)",
        expected: err(ErrorType.NUM),
      },
    ],

    // ---------- CUMPRINC ----------
    [
      "CUMPRINC returns cumulative principal for year 2 of a 30-year mortgage",
      {
        formula: "=CUMPRINC(0.09/12,30*12,125000,13,24,0)",
        expected: approx(-934.11, 2),
      },
    ],
    [
      "CUMPRINC summed over the full term equals -pv when fv=0",
      {
        formula: "=CUMPRINC(0.05/12,60,10000,1,60,0)",
        expected: approx(-10000, 6),
      },
    ],
    [
      "CUMPRINC rejects rate = 0 with #NUM!",
      {
        formula: "=CUMPRINC(0,12,10000,1,6,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CUMPRINC rejects an invalid type with #NUM!",
      {
        formula: "=CUMPRINC(0.05/12,120,10000,1,12,2)",
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});
