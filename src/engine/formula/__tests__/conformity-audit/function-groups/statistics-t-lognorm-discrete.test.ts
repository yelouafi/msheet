import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 38 statistics t / lognorm / discrete", () => {
  runCases([
    // -----------------------------------------------------------------------
    // T.DIST
    // -----------------------------------------------------------------------
    [
      "T.DIST(-1, 10, TRUE) returns the left-tail CDF",
      {
        formula: "=T.DIST(-1,10,TRUE)",
        expected: approx(0.1704465, 6),
      },
    ],
    [
      "T.DIST(-1, 10, FALSE) returns the density",
      {
        formula: "=T.DIST(-1,10,FALSE)",
        expected: approx(0.2303620, 6),
      },
    ],
    [
      "T.DIST(60, 1, TRUE) matches MS example",
      {
        formula: "=T.DIST(60,1,TRUE)",
        expected: approx(0.994695, 6),
      },
    ],
    [
      "T.DIST rejects deg_freedom < 1 with #NUM!",
      {
        formula: "=T.DIST(1,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // T.DIST.2T
    // -----------------------------------------------------------------------
    [
      "T.DIST.2T(1.96, 60) matches MS example",
      {
        formula: "=T.DIST.2T(1.96,60)",
        expected: approx(0.054645, 6),
      },
    ],
    [
      "T.DIST.2T rejects negative x with #NUM!",
      {
        formula: "=T.DIST.2T(-1,60)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "T.DIST.2T rejects deg_freedom < 1 with #NUM!",
      {
        formula: "=T.DIST.2T(1.96,0)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // T.DIST.RT
    // -----------------------------------------------------------------------
    [
      "T.DIST.RT(1.96, 60) matches MS example",
      {
        formula: "=T.DIST.RT(1.96,60)",
        expected: approx(0.027322, 6),
      },
    ],
    [
      "T.DIST.RT rejects deg_freedom < 1 with #NUM!",
      {
        formula: "=T.DIST.RT(1.96,0)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // T.INV
    // -----------------------------------------------------------------------
    [
      "T.INV(0.75, 2) returns the left-tail inverse ~0.8165",
      {
        formula: "=T.INV(0.75,2)",
        expected: approx(0.8164966, 5),
      },
    ],
    [
      "T.INV(0.5, 10) returns zero at the median",
      {
        formula: "=T.INV(0.5,10)",
        expected: approx(0, 9),
      },
    ],
    [
      "T.INV rejects probability <= 0 with #NUM!",
      {
        formula: "=T.INV(0,10)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "T.INV rejects probability >= 1 with #NUM!",
      {
        formula: "=T.INV(1,10)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // T.INV.2T
    // -----------------------------------------------------------------------
    [
      "T.INV.2T(0.5, 60) returns the positive two-tailed inverse ~0.679",
      {
        formula: "=T.INV.2T(0.5,60)",
        expected: approx(0.6786, 4),
      },
    ],
    [
      "T.INV.2T rejects probability <= 0 with #NUM!",
      {
        formula: "=T.INV.2T(0,60)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // TDIST legacy
    // -----------------------------------------------------------------------
    [
      "TDIST(1.96, 60, 2) matches T.DIST.2T",
      {
        formula: "=TDIST(1.96,60,2)",
        expected: approx(0.054645, 6),
      },
    ],
    [
      "TDIST(1.96, 60, 1) matches T.DIST.RT",
      {
        formula: "=TDIST(1.96,60,1)",
        expected: approx(0.027322, 6),
      },
    ],
    [
      "TDIST rejects negative x with #NUM!",
      {
        formula: "=TDIST(-1,60,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TDIST rejects tails outside {1,2} with #NUM!",
      {
        formula: "=TDIST(1.96,60,3)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // TINV (legacy two-tailed inverse alias)
    // -----------------------------------------------------------------------
    [
      "TINV(0.5, 60) matches T.INV.2T as the legacy two-tailed inverse",
      {
        formula: "=TINV(0.5,60)",
        expected: approx(0.6786, 4),
      },
    ],

    // -----------------------------------------------------------------------
    // T.TEST / TTEST
    // -----------------------------------------------------------------------
    [
      "T.TEST paired two-tailed (type=1, tails=2) matches MS example",
      {
        formula: "=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)",
        expected: approx(0.19602, 5),
      },
    ],
    [
      "T.TEST two-sample equal-variance (type=2, tails=2)",
      {
        formula: "=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,2)",
        expected: approx(0.19200, 5),
      },
    ],
    [
      "T.TEST two-sample unequal-variance (type=3, tails=2)",
      {
        formula: "=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,3)",
        expected: approx(0.20229, 5),
      },
    ],
    [
      "TTEST (legacy alias) matches T.TEST for paired two-tailed",
      {
        formula: "=TTEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)",
        expected: approx(0.19602, 5),
      },
    ],
    [
      "T.TEST rejects tails outside {1,2} with #NUM!",
      {
        formula: "=T.TEST({1,2,3},{4,5,6},3,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "T.TEST rejects type outside {1,2,3} with #NUM!",
      {
        formula: "=T.TEST({1,2,3},{4,5,6},2,4)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // LOGNORM.DIST
    // -----------------------------------------------------------------------
    [
      "LOGNORM.DIST(4, 3.5, 1.2, TRUE) matches MS example (CDF)",
      {
        formula: "=LOGNORM.DIST(4,3.5,1.2,TRUE)",
        expected: approx(0.0390836, 6),
      },
    ],
    [
      "LOGNORM.DIST(4, 3.5, 1.2, FALSE) matches MS example (PDF)",
      {
        formula: "=LOGNORM.DIST(4,3.5,1.2,FALSE)",
        expected: approx(0.0176176, 6),
      },
    ],
    [
      "LOGNORM.DIST rejects x <= 0 with #NUM!",
      {
        formula: "=LOGNORM.DIST(0,3.5,1.2,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "LOGNORM.DIST rejects standard_dev <= 0 with #NUM!",
      {
        formula: "=LOGNORM.DIST(4,3.5,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // LOGNORM.INV / LOGINV
    // -----------------------------------------------------------------------
    [
      "LOGNORM.INV(0.0390836, 3.5, 1.2) round-trips LOGNORM.DIST",
      {
        formula: "=LOGNORM.INV(0.0390836,3.5,1.2)",
        expected: approx(4, 3),
      },
    ],
    [
      "LOGINV (legacy alias) matches LOGNORM.INV",
      {
        formula: "=LOGINV(0.0390836,3.5,1.2)",
        expected: approx(4, 3),
      },
    ],
    [
      "LOGNORM.INV rejects probability <= 0 with #NUM!",
      {
        formula: "=LOGNORM.INV(0,3.5,1.2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "LOGNORM.INV rejects probability >= 1 with #NUM!",
      {
        formula: "=LOGNORM.INV(1,3.5,1.2)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // LOGNORMDIST (legacy CDF only)
    // -----------------------------------------------------------------------
    [
      "LOGNORMDIST(4, 3.5, 1.2) matches LOGNORM.DIST CDF form",
      {
        formula: "=LOGNORMDIST(4,3.5,1.2)",
        expected: approx(0.0390836, 6),
      },
    ],
    [
      "LOGNORMDIST rejects x <= 0 with #NUM!",
      {
        formula: "=LOGNORMDIST(0,3.5,1.2)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // HYPGEOM.DIST / HYPGEOMDIST
    // -----------------------------------------------------------------------
    [
      "HYPGEOM.DIST(1, 4, 8, 20, FALSE) matches MS example (PMF)",
      {
        formula: "=HYPGEOM.DIST(1,4,8,20,FALSE)",
        expected: approx(0.3632611, 6),
      },
    ],
    [
      "HYPGEOM.DIST(1, 4, 8, 20, TRUE) returns P(X <= 1)",
      {
        formula: "=HYPGEOM.DIST(1,4,8,20,TRUE)",
        expected: approx(0.4654283, 6),
      },
    ],
    [
      "HYPGEOMDIST(1, 4, 8, 20) matches HYPGEOM.DIST PMF form",
      {
        formula: "=HYPGEOMDIST(1,4,8,20)",
        expected: approx(0.3632611, 6),
      },
    ],
    [
      "HYPGEOM.DIST rejects sample_s > number_sample with #NUM!",
      {
        formula: "=HYPGEOM.DIST(5,4,8,20,FALSE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "HYPGEOM.DIST rejects sample_s > population_s with #NUM!",
      {
        formula: "=HYPGEOM.DIST(9,10,8,20,FALSE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // NEGBINOM.DIST / NEGBINOMDIST
    // -----------------------------------------------------------------------
    [
      "NEGBINOM.DIST(10, 5, 0.25, FALSE) matches MS example (PMF)",
      {
        formula: "=NEGBINOM.DIST(10,5,0.25,FALSE)",
        expected: approx(0.0550487, 6),
      },
    ],
    [
      "NEGBINOM.DIST(10, 5, 0.25, TRUE) returns cumulative probability",
      {
        formula: "=NEGBINOM.DIST(10,5,0.25,TRUE)",
        expected: approx(0.3135141, 6),
      },
    ],
    [
      "NEGBINOMDIST(10, 5, 0.25) matches the NEGBINOM.DIST PMF form",
      {
        formula: "=NEGBINOMDIST(10,5,0.25)",
        expected: approx(0.0550487, 6),
      },
    ],
    [
      "NEGBINOM.DIST rejects probability_s > 1 with #NUM!",
      {
        formula: "=NEGBINOM.DIST(10,5,1.5,FALSE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "NEGBINOM.DIST rejects number_s < 1 with #NUM!",
      {
        formula: "=NEGBINOM.DIST(10,0,0.25,FALSE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // WEIBULL.DIST / WEIBULL
    // -----------------------------------------------------------------------
    [
      "WEIBULL.DIST(105, 20, 100, TRUE) matches MS example (CDF)",
      {
        formula: "=WEIBULL.DIST(105,20,100,TRUE)",
        expected: approx(0.929581, 6),
      },
    ],
    [
      "WEIBULL.DIST(105, 20, 100, FALSE) returns the density",
      {
        formula: "=WEIBULL.DIST(105,20,100,FALSE)",
        expected: approx(0.035589, 5),
      },
    ],
    [
      "WEIBULL (legacy alias) matches WEIBULL.DIST",
      {
        formula: "=WEIBULL(105,20,100,TRUE)",
        expected: approx(0.929581, 6),
      },
    ],
    [
      "WEIBULL.DIST rejects alpha <= 0 with #NUM!",
      {
        formula: "=WEIBULL.DIST(105,0,100,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "WEIBULL.DIST rejects x < 0 with #NUM!",
      {
        formula: "=WEIBULL.DIST(-1,20,100,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // PROB
    // -----------------------------------------------------------------------
    [
      "PROB with lower=upper returns the point probability",
      {
        formula: "=PROB({0,1,2,3},{0.2,0.3,0.1,0.4},2)",
        expected: approx(0.1, 9),
      },
    ],
    [
      "PROB sums probabilities for values in [lower, upper]",
      {
        formula: "=PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,3)",
        expected: approx(0.8, 9),
      },
    ],
    [
      "PROB rejects probabilities that do not sum to 1 with #NUM!",
      {
        formula: "=PROB({0,1,2,3},{0.2,0.3,0.1,0.3},1,3)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "PROB rejects mismatched range sizes with #N/A",
      {
        formula: "=PROB({0,1,2},{0.2,0.3,0.1,0.4},1,3)",
        expected: err(ErrorType.NA),
      },
    ],
    [
      "PROB pairs x_range and prob_range by cell position rather than by independently filtered numeric order",
      {
        formula: "=PROB(A1:A4,B1:B4,2,4)",
        grid: [
          [1, 0.2],
          [2, null],
          [null, 0.3],
          [4, 0.5],
        ],
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});
