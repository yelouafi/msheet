import { describe, it } from "vitest";
import {
  approx,
  err,
  matrix,
  runAuditCase,
  type AuditFormulaCase,
  ErrorType,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const forecastEtsSampleValues = [
  2644539,
  2359800,
  2925918,
  3024973,
  3177100,
  3419595,
  3649702,
  3650668,
  3191526,
  3249428,
  2971484,
  3074209,
  2785466,
  2515361,
  3105958,
  3139059,
  3380355,
  3612886,
  3765824,
  3771842,
  3356365,
  3490100,
  3163659,
  3167124,
  2883810,
  2610667,
  3129205,
  3200527,
  3547804,
  3766323,
  3935589,
  3917884,
  3564970,
  3602455,
  3326859,
  3441693,
  3211600,
  2998119,
  3472440,
  3563007,
  3820570,
  4107195,
  4284443,
  4356216,
  3819379,
  3844987,
  3478890,
  3443039,
  3204637,
  2966477,
  3593364,
  3604104,
  3933016,
  4146797,
  4176486,
  4347059,
  3781168,
] as const;

const forecastEtsSampleGrid = forecastEtsSampleValues.map((value, index) => [
  index + 1,
  value,
]);

describe("conformity audit: batch 14 statistics regression and dispersion (planned / TDD north star)", () => {
  describe("variance and standard deviation", () => {
    runCases([
      [
        "VAR matches sample variance",
        {
          formula: "=VAR(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "VAR.S matches sample variance",
        {
          formula: "=VAR.S(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "VAR.P matches population variance",
        {
          formula: "=VAR.P(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.666666667, 9),
        },
      ],
      [
        "VARP matches population variance",
        {
          formula: "=VARP(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.666666667, 9),
        },
      ],
      [
        "STDEV matches sample standard deviation",
        {
          formula: "=STDEV(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "STDEV.S matches sample standard deviation",
        {
          formula: "=STDEV.S(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "STDEV.P matches population standard deviation",
        {
          formula: "=STDEV.P(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.816496581, 9),
        },
      ],
      [
        "STDEVP matches population standard deviation",
        {
          formula: "=STDEVP(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.816496581, 9),
        },
      ],
    ]);
  });

  describe("covariance and correlation", () => {
    runCases([
      [
        "COVAR matches population covariance",
        {
          formula: "=COVAR(A1:A3,B1:B3)",
          grid: [
            [1, 2],
            [2, 4],
            [3, 6],
          ],
          expected: approx(1.333333333, 9),
        },
      ],
      [
        "COVARIANCE.P matches population covariance",
        {
          formula: "=COVARIANCE.P(A1:A3,B1:B3)",
          grid: [
            [1, 2],
            [2, 4],
            [3, 6],
          ],
          expected: approx(1.333333333, 9),
        },
      ],
      [
        "COVARIANCE.S matches sample covariance",
        {
          formula: "=COVARIANCE.S(A1:A3,B1:B3)",
          grid: [
            [1, 2],
            [2, 4],
            [3, 6],
          ],
          expected: 2,
        },
      ],
      [
        "CORREL returns the Pearson correlation coefficient",
        {
          formula: "=CORREL(A1:A3,B1:B3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
      [
        "PEARSON returns the Pearson correlation coefficient",
        {
          formula: "=PEARSON(A1:A3,B1:B3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
      [
        "RSQ returns the coefficient of determination",
        {
          formula: "=RSQ(A1:A3,B1:B3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
    ]);
  });

  describe("linear regression", () => {
    runCases([
      [
        "SLOPE returns the regression slope",
        {
          formula: "=SLOPE(B1:B3,A1:A3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 2,
        },
      ],
      [
        "INTERCEPT returns the regression intercept",
        {
          formula: "=INTERCEPT(B1:B3,A1:A3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
      [
        "STEYX is zero for a perfectly linear relationship",
        {
          formula: "=STEYX(B1:B3,A1:A3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 0,
        },
      ],
    ]);
  });

  describe("forecast and spill-oriented regression functions - planned / TDD north star", () => {
    runCases([
      [
        "FORECAST matches the documented linear-regression prediction",
        {
          formula: "=FORECAST(30,{6;7;9;15;21},{20;28;31;38;40})",
          expected: approx(10.607253, 6),
        },
      ],
      [
        "FORECAST.LINEAR matches the documented linear-regression prediction",
        {
          formula: "=FORECAST.LINEAR(30,{6;7;9;15;21},{20;28;31;38;40})",
          expected: approx(10.607253, 6),
        },
      ],
      [
        "FORECAST.LINEAR rejects a nonnumeric x value",
        {
          formula: '=FORECAST.LINEAR("a",{1;2;3},{1;2;3})',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "LINEST returns the slope and intercept as a row array",
        {
          formula: "=LINEST({2;4;6;8},{1;2;3;4})",
          expected: matrix([[2, 0]]),
        },
      ],
      [
        "LINEST exposes regression diagnostics when stats is TRUE",
        {
          formula: "=INDEX(LINEST({2;4;6;8},{1;2;3;4},TRUE,TRUE),3,1)",
          expected: 1,
        },
      ],
      [
        "LOGEST returns the exponential multiplier and intercept as a row array",
        {
          formula: "=LOGEST({2;4;8;16},{1;2;3;4})",
          expected: matrix([[2, 1]]),
        },
      ],
      [
        "LOGEST rejects non-positive known_y values",
        {
          formula: "=LOGEST({1;2;-1;4},{1;2;3;4})",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "TREND spills projected linear values for each requested x",
        {
          formula: "=TREND({2;4;6;8},{1;2;3;4},{5;6})",
          expected: matrix([[10], [12]]),
        },
      ],
      [
        "TREND rejects mismatched known_x and known_y lengths",
        {
          formula: "=TREND({1;2;3},{1;2;3;4})",
          expected: err(ErrorType.REF),
        },
      ],
      [
        "GROWTH spills projected exponential values for each requested x",
        {
          formula: "=GROWTH({2;4;8;16},{1;2;3;4},{5;6})",
          expected: matrix([[32], [64]]),
        },
      ],
      [
        "GROWTH rejects non-positive known_y values",
        {
          formula: "=GROWTH({1;2;0;4},{1;2;3;4})",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "LINEST defaults known_x to {1,2,...,n} when omitted",
        {
          formula: "=LINEST({2;4;6;8})",
          expected: matrix([[2, 0]]),
        },
      ],
      [
        "LINEST accepts an explicit omitted known_x argument when later flags are supplied",
        {
          formula: "=LINEST({2;4;6;8},,FALSE)",
          expected: matrix([[2, 0]]),
        },
      ],
      [
        "LINEST with const=FALSE forces intercept to zero",
        {
          formula: "=LINEST({2;4;6;8},{1;2;3;4},FALSE)",
          expected: matrix([[2, 0]]),
        },
      ],
      [
        "LINEST stats=TRUE returns a 5-row diagnostics grid (row 5 residual SS)",
        {
          formula: "=INDEX(LINEST({2;4;6;8},{1;2;3;4},TRUE,TRUE),5,2)",
          expected: 0,
        },
      ],
      [
        "LINEST multi-variable regression returns coefficient row in m_k..m_1,b order",
        {
          // y = 1 + 2*x1 + 3*x2 for (x1,x2) in {(1,1),(2,1),(1,2),(2,2)} → y = {6,8,9,11}
          formula: "=LINEST({6;8;9;11},{1,1;2,1;1,2;2,2})",
          expected: matrix([[3, 2, 1]]),
        },
      ],
      [
        "LOGEST with const=FALSE forces intercept to 1",
        {
          // y = 2^x has b=1 even without forcing; pick y=2^x and check b=1.
          formula: "=INDEX(LOGEST({2;4;8;16},{1;2;3;4},FALSE),1,2)",
          expected: 1,
        },
      ],
      [
        "LOGEST accepts an explicit omitted known_x argument when later flags are supplied",
        {
          formula: "=LOGEST({2;4;8;16},,FALSE)",
          expected: matrix([[2, 1]]),
        },
      ],
      [
        "LOGEST stats=TRUE returns a 5-row diagnostics grid with r-squared in row 3",
        {
          formula: "=INDEX(LOGEST({2;4;8;16},{1;2;3;4},TRUE,TRUE),3,1)",
          expected: 1,
        },
      ],
      [
        "TREND defaults known_x and new_x to the training indices",
        {
          formula: "=TREND({2;4;6;8})",
          expected: matrix([[2], [4], [6], [8]]),
        },
      ],
      [
        "TREND accepts an explicit omitted known_x argument when new_x is supplied",
        {
          formula: "=TREND({2;4;6;8},,{5;6})",
          expected: matrix([[10], [12]]),
        },
      ],
      [
        "TREND preserves new_xs orientation for a row vector of new xs",
        {
          formula: "=TREND({2;4;6;8},{1;2;3;4},{5,6})",
          expected: matrix([[10, 12]]),
        },
      ],
      [
        "TREND with const=FALSE forces the fit through the origin",
        {
          // y=2x perfectly, so forcing through origin still slopes at 2.
          formula: "=TREND({2;4;6;8},{1;2;3;4},{5},FALSE)",
          expected: matrix([[10]]),
        },
      ],
      [
        "GROWTH defaults known_x and new_x to the training indices",
        {
          formula: "=GROWTH({2;4;8;16})",
          expected: matrix([[2], [4], [8], [16]]),
        },
      ],
      [
        "GROWTH accepts an explicit omitted known_x argument when new_x is supplied",
        {
          formula: "=GROWTH({2;4;8;16},,{5;6})",
          expected: matrix([[32], [64]]),
        },
      ],
      [
        "INDEX consumes a spilled LINEST result to pluck the slope",
        {
          formula: "=INDEX(LINEST({2;4;6;8},{1;2;3;4}),1,1)",
          expected: 2,
        },
      ],
      [
        "INDEX consumes a spilled TREND result to pluck a projected value",
        {
          formula: "=INDEX(TREND({2;4;6;8},{1;2;3;4},{5;6}),2,1)",
          expected: 12,
        },
      ],
      [
        "FORECAST.ETS extrapolates a perfect linear series when seasonality is disabled",
        {
          formula: "=FORECAST.ETS(6,{2;4;6;8;10},{1;2;3;4;5},0)",
          expected: 12,
        },
      ],
      [
        "FORECAST.ETS allows default seasonality before explicit completion and aggregation",
        {
          formula: "=FORECAST.ETS(6,{2;4;6;8;10},{1;2;3;4;5},,1,0)",
          expected: 12,
        },
      ],
      [
        "FORECAST.ETS rejects a non-constant timeline with #NUM!",
        {
          formula: "=FORECAST.ETS(10,{1;2;3;4},{1;2;4;8})",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "FORECAST.ETS rejects mismatched timeline and value lengths with #N/A",
        {
          formula: "=FORECAST.ETS(10,{1;2;3},{1;2;3;4})",
          expected: err(ErrorType.NA),
        },
      ],
      [
        "FORECAST.ETS.CONFINT collapses to zero on a perfect linear fit",
        {
          formula: "=FORECAST.ETS.CONFINT(6,{2;4;6;8;10},{1;2;3;4;5},0.95,0)",
          expected: 0,
        },
      ],
      [
        "FORECAST.ETS.CONFINT allows default confidence before explicit seasonality",
        {
          formula: "=FORECAST.ETS.CONFINT(6,{2;4;6;8;10},{1;2;3;4;5},,0,1,0)",
          expected: 0,
        },
      ],
      [
        "FORECAST.ETS.CONFINT rejects confidence levels outside (0,1)",
        {
          formula: "=FORECAST.ETS.CONFINT(58,B1:B57,A1:A57,0)",
          grid: forecastEtsSampleGrid,
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "FORECAST.ETS.SEASONALITY detects a 12-step cycle in the Excel sample series",
        {
          formula: "=FORECAST.ETS.SEASONALITY(B1:B57,A1:A57)",
          grid: forecastEtsSampleGrid,
          expected: 12,
        },
      ],
      [
        "FORECAST.ETS.SEASONALITY allows default completion before aggregation",
        {
          formula: "=FORECAST.ETS.SEASONALITY(B1:B57,A1:A57,,0)",
          grid: forecastEtsSampleGrid,
          expected: 12,
        },
      ],
      [
        "FORECAST.ETS.STAT returns the detected step size for the Excel sample series",
        {
          formula: "=FORECAST.ETS.STAT(B1:B57,A1:A57,8)",
          grid: forecastEtsSampleGrid,
          expected: 1,
        },
      ],
      [
        "FORECAST.ETS.STAT allows default seasonality before explicit completion and aggregation",
        {
          formula: "=FORECAST.ETS.STAT(B1:B57,A1:A57,8,,1,0)",
          grid: forecastEtsSampleGrid,
          expected: 1,
        },
      ],
      [
        "FORECAST.ETS.STAT rejects statistic_type outside 1..8",
        {
          formula: "=FORECAST.ETS.STAT(B1:B57,A1:A57,9)",
          grid: forecastEtsSampleGrid,
          expected: err(ErrorType.NUM),
        },
      ],
    ]);
  });
});
