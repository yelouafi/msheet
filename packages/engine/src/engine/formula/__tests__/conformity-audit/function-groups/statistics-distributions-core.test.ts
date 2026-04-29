import { describe, it } from "vitest";
import {
  approx,
  ErrorType,
  err,
  matrix,
  runAuditCase,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: statistics core distributions (planned / TDD north star)", () => {
  describe("binomial family", () => {
    runCases([
      [
        "BINOM.DIST returns the probability mass for an exact number of successes",
        {
          formula: "=BINOM.DIST(6,10,0.5,FALSE)",
          expected: approx(0.205078125, 9),
        },
      ],
      [
        "BINOM.DIST returns #NUM! when number_s exceeds trials",
        {
          formula: "=BINOM.DIST(11,10,0.5,TRUE)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "BINOM.DIST.RANGE returns the probability across an inclusive success range",
        {
          formula: "=BINOM.DIST.RANGE(10,0.5,6)",
          expected: approx(0.205078125, 9),
        },
      ],
      [
        "BINOM.INV returns the smallest k whose cumulative probability reaches alpha",
        {
          formula: "=BINOM.INV(6,0.5,0.75)",
          expected: 4,
        },
      ],
      [
        "BINOM.INV rejects alpha at the edge of the open interval",
        {
          formula: "=BINOM.INV(10,0.5,0)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "BINOMDIST matches the legacy alias contract",
        {
          formula: "=BINOMDIST(6,10,0.5,TRUE)",
          expected: approx(0.828125, 6),
        },
      ],
      [
        "CRITBINOM matches the legacy inverse binomial contract",
        {
          formula: "=CRITBINOM(6,0.5,0.75)",
          expected: 4,
        },
      ],
      [
        "BINOM.DIST lifts element-wise over a row array of success counts",
        {
          formula: "=BINOM.DIST({0,1},1,0.5,FALSE)",
          expected: matrix([[0.5, 0.5]]),
        },
      ],
    ]);
  });

  describe("exponential family", () => {
    runCases([
      [
        "EXPON.DIST returns the cumulative distribution function",
        {
          formula: "=EXPON.DIST(0.2,10,TRUE)",
          expected: approx(0.864664717, 9),
        },
      ],
      [
        "EXPONDIST returns the legacy probability density contract",
        {
          formula: "=EXPONDIST(0.2,10,FALSE)",
          expected: approx(1.35335283, 8),
        },
      ],
      [
        "GAUSS returns the area between 0 and z under the standard normal curve",
        {
          formula: "=GAUSS(2)",
          expected: approx(0.47725, 5),
        },
      ],
      [
        "EXPON.DIST lifts element-wise over a row array of x values",
        {
          formula: "=EXPON.DIST({0,0},1,TRUE)",
          expected: matrix([[0, 0]]),
        },
      ],
    ]);
  });

  describe("normal family", () => {
    runCases([
      [
        "NORM.DIST returns the cumulative normal distribution",
        {
          formula: "=NORM.DIST(42,40,1.5,TRUE)",
          expected: approx(0.908789, 6),
        },
      ],
      [
        "NORM.DIST rejects a non-positive standard deviation",
        {
          formula: "=NORM.DIST(42,40,0,TRUE)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "NORM.INV inverts the normal cumulative distribution",
        {
          formula: "=NORM.INV(0.908789,40,1.5)",
          expected: approx(42, 5),
        },
      ],
      [
        "NORM.S.DIST returns the standard normal cumulative distribution",
        {
          formula: "=NORM.S.DIST(1.333333,TRUE)",
          expected: approx(0.908789, 6),
        },
      ],
      [
        "NORM.S.INV returns zero at a 0.5 probability",
        {
          formula: "=NORM.S.INV(0.5)",
          expected: 0,
        },
      ],
      [
        "NORM.S.INV rejects a probability of one",
        {
          formula: "=NORM.S.INV(1)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "NORMDIST matches the legacy cumulative normal contract",
        {
          formula: "=NORMDIST(42,40,1.5,TRUE)",
          expected: approx(0.908789, 6),
        },
      ],
      [
        "NORMINV matches the legacy inverse normal contract",
        {
          formula: "=NORMINV(0.908789,40,1.5)",
          expected: approx(42, 5),
        },
      ],
      [
        "NORMSDIST matches the legacy standard normal cumulative contract",
        {
          formula: "=NORMSDIST(1.333333)",
          expected: approx(0.908789, 6),
        },
      ],
      [
        "NORMSINV matches the legacy inverse standard normal contract",
        {
          formula: "=NORMSINV(0.9088)",
          expected: approx(1.3334, 4),
        },
      ],
      [
        "PHI returns the standard normal probability density",
        {
          formula: "=PHI(0)",
          expected: approx(0.39894228, 8),
        },
      ],
      [
        "NORM.S.DIST lifts element-wise over a row array of z values",
        {
          formula: "=NORM.S.DIST({0,0},TRUE)",
          expected: matrix([[0.5, 0.5]]),
        },
      ],
    ]);
  });

  describe("poisson family", () => {
    runCases([
      [
        "POISSON returns the cumulative legacy Poisson distribution",
        {
          formula: "=POISSON(2,5,TRUE)",
          expected: approx(0.12465202, 8),
        },
      ],
      [
        "POISSON returns #NUM! for a negative x",
        {
          formula: "=POISSON(-1,5,FALSE)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "POISSON.DIST returns the Poisson probability mass function",
        {
          formula: "=POISSON.DIST(2,5,FALSE)",
          expected: approx(0.08422434, 8),
        },
      ],
      [
        "POISSON.DIST accepts a zero mean and returns the degenerate mass at x = 0",
        {
          formula: "=POISSON.DIST(0,0,FALSE)",
          expected: 1,
        },
      ],
      [
        "POISSON.DIST lifts element-wise over a row array of x values",
        {
          formula: "=INDEX(POISSON.DIST({0,1},1,TRUE),1,2)",
          expected: approx(0.73575888, 8),
        },
      ],
    ]);
  });
});
