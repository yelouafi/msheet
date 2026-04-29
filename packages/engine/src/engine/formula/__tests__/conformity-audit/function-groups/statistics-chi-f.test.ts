import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 37 statistics chi / f", () => {
  runCases([
    // -----------------------------------------------------------------------
    // CHISQ.DIST
    // -----------------------------------------------------------------------
    [
      "CHISQ.DIST(0.5, 1, TRUE) returns the cumulative CDF from MS example",
      {
        formula: "=CHISQ.DIST(0.5,1,TRUE)",
        expected: approx(0.5204998778, 9),
      },
    ],
    [
      "CHISQ.DIST(0.5, 1, FALSE) returns the density from MS example",
      {
        formula: "=CHISQ.DIST(0.5,1,FALSE)",
        expected: approx(0.4393912895, 9),
      },
    ],
    [
      "CHISQ.DIST(2, 3, TRUE) returns the cumulative CDF",
      {
        formula: "=CHISQ.DIST(2,3,TRUE)",
        expected: approx(0.4275932955, 9),
      },
    ],
    [
      "CHISQ.DIST rejects negative x with #NUM!",
      {
        formula: "=CHISQ.DIST(-1,3,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CHISQ.DIST rejects df < 1 with #NUM!",
      {
        formula: "=CHISQ.DIST(1,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // CHISQ.DIST.RT
    // -----------------------------------------------------------------------
    [
      "CHISQ.DIST.RT(18.307, 10) returns ~0.05 (upper 5% tail at df=10)",
      {
        formula: "=CHISQ.DIST.RT(18.307,10)",
        expected: approx(0.0500005891, 9),
      },
    ],
    [
      "CHISQ.DIST.RT(3.841, 1) returns ~0.05 (upper 5% tail at df=1)",
      {
        formula: "=CHISQ.DIST.RT(3.841,1)",
        expected: approx(0.0500136838, 9),
      },
    ],
    [
      "CHISQ.DIST.RT rejects df < 1 with #NUM!",
      {
        formula: "=CHISQ.DIST.RT(18.307,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CHISQ.DIST.RT rejects negative x with #NUM!",
      {
        formula: "=CHISQ.DIST.RT(-1,10)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // CHIDIST (legacy right-tail alias)
    // -----------------------------------------------------------------------
    [
      "CHIDIST(18.307, 10) matches CHISQ.DIST.RT as the legacy right-tail alias",
      {
        formula: "=CHIDIST(18.307,10)",
        expected: approx(0.0500005891, 9),
      },
    ],
    [
      "CHIDIST(1, 2) returns exp(-1/2) as the df=2 right-tail CDF",
      {
        formula: "=CHIDIST(1,2)",
        expected: approx(0.6065306597, 9),
      },
    ],

    // -----------------------------------------------------------------------
    // CHISQ.INV
    // -----------------------------------------------------------------------
    [
      "CHISQ.INV(0.5204999, 1) inverts CHISQ.DIST(0.5, 1, TRUE)",
      {
        formula: "=CHISQ.INV(0.5204999,1)",
        expected: approx(0.5, 5),
      },
    ],
    [
      "CHISQ.INV(0.9, 2) returns 2·ln(10) (closed form at df=2)",
      {
        formula: "=CHISQ.INV(0.9,2)",
        expected: approx(4.605170186, 9),
      },
    ],
    [
      "CHISQ.INV rejects probability >= 1 with #NUM!",
      {
        formula: "=CHISQ.INV(1,5)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CHISQ.INV rejects probability < 0 with #NUM!",
      {
        formula: "=CHISQ.INV(-0.1,5)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // CHISQ.INV.RT
    // -----------------------------------------------------------------------
    [
      "CHISQ.INV.RT(0.05, 10) returns the upper 5% critical value ~18.307",
      {
        formula: "=CHISQ.INV.RT(0.05,10)",
        expected: approx(18.30703805, 8),
      },
    ],
    [
      "CHISQ.INV.RT rejects probability > 1 with #NUM!",
      {
        formula: "=CHISQ.INV.RT(1.5,5)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CHISQ.INV.RT rejects probability <= 0 with #NUM!",
      {
        formula: "=CHISQ.INV.RT(0,5)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // CHIINV (legacy right-tail inverse alias)
    // -----------------------------------------------------------------------
    [
      "CHIINV(0.05, 10) matches CHISQ.INV.RT as the legacy right-tail inverse",
      {
        formula: "=CHIINV(0.05,10)",
        expected: approx(18.30703805, 8),
      },
    ],

    // -----------------------------------------------------------------------
    // CHISQ.TEST / CHITEST
    // -----------------------------------------------------------------------
    [
      "CHISQ.TEST over a 1D 4-cell column returns the goodness-of-fit p-value",
      {
        // chi2 = (13^2/45 + 20^2/55 + 30^2/45 + 30^2/55), df = 4 - 1 = 3
        formula: "=CHISQ.TEST({58;35;75;25},{45;55;45;55})",
        expected: approx(2.8685e-10, 13),
      },
    ],
    [
      "CHITEST (legacy alias) matches CHISQ.TEST",
      {
        formula: "=CHITEST({58;35;75;25},{45;55;45;55})",
        expected: approx(2.8685e-10, 13),
      },
    ],
    [
      "CHISQ.TEST returns #N/A when the two ranges have different shapes",
      {
        formula: "=CHISQ.TEST({58;35;75},{45;55})",
        expected: err(ErrorType.NA),
      },
    ],

    // -----------------------------------------------------------------------
    // F.DIST
    // -----------------------------------------------------------------------
    [
      "F.DIST(15.2069, 6, 4, TRUE) returns the left-tail CDF ~0.99",
      {
        formula: "=F.DIST(15.2069,6,4,TRUE)",
        expected: approx(0.9900000430, 9),
      },
    ],
    [
      "F.DIST(15.2069, 6, 4, FALSE) returns the density",
      {
        formula: "=F.DIST(15.2069,6,4,FALSE)",
        expected: approx(0.001223792, 8),
      },
    ],
    [
      "F.DIST(1, 2, 2, TRUE) = 0.5 (closed form at d1=d2=2)",
      {
        formula: "=F.DIST(1,2,2,TRUE)",
        expected: approx(0.5, 9),
      },
    ],
    [
      "F.DIST rejects negative x with #NUM!",
      {
        formula: "=F.DIST(-1,6,4,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "F.DIST rejects deg_freedom1 < 1 with #NUM!",
      {
        formula: "=F.DIST(1,0,4,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "F.DIST rejects deg_freedom2 < 1 with #NUM!",
      {
        formula: "=F.DIST(1,6,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // F.DIST.RT
    // -----------------------------------------------------------------------
    [
      "F.DIST.RT(15.2069, 6, 4) returns the right-tail CDF ~0.01",
      {
        formula: "=F.DIST.RT(15.2069,6,4)",
        expected: approx(0.009999957, 9),
      },
    ],
    [
      "F.DIST.RT rejects deg_freedom1 < 1 with #NUM!",
      {
        formula: "=F.DIST.RT(15.2069,0,4)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // FDIST (legacy right-tail alias)
    // -----------------------------------------------------------------------
    [
      "FDIST(15.2069, 6, 4) matches F.DIST.RT as the legacy right-tail alias",
      {
        formula: "=FDIST(15.2069,6,4)",
        expected: approx(0.009999957, 9),
      },
    ],

    // -----------------------------------------------------------------------
    // F.INV
    // -----------------------------------------------------------------------
    [
      "F.INV(0.99, 6, 4) inverts F.DIST left tail",
      {
        formula: "=F.INV(0.99,6,4)",
        expected: approx(15.20686486, 8),
      },
    ],
    [
      "F.INV rejects probability >= 1 with #NUM!",
      {
        formula: "=F.INV(1,6,4)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "F.INV rejects probability < 0 with #NUM!",
      {
        formula: "=F.INV(-0.1,6,4)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // F.INV.RT
    // -----------------------------------------------------------------------
    [
      "F.INV.RT(0.01, 6, 4) returns the 1% upper critical value ~15.2069",
      {
        formula: "=F.INV.RT(0.01,6,4)",
        expected: approx(15.20686486, 8),
      },
    ],
    [
      "F.INV.RT rejects probability <= 0 with #NUM!",
      {
        formula: "=F.INV.RT(0,6,4)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "F.INV.RT rejects probability > 1 with #NUM!",
      {
        formula: "=F.INV.RT(1.5,6,4)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -----------------------------------------------------------------------
    // FINV (legacy right-tail inverse alias)
    // -----------------------------------------------------------------------
    [
      "FINV(0.01, 6, 4) matches F.INV.RT as the legacy right-tail inverse",
      {
        formula: "=FINV(0.01,6,4)",
        expected: approx(15.20686486, 8),
      },
    ],

    // -----------------------------------------------------------------------
    // F.TEST / FTEST
    // -----------------------------------------------------------------------
    [
      "F.TEST over two 5-value samples returns the two-tailed p-value",
      {
        formula: "=F.TEST({6;7;9;15;21},{20;28;31;38;40})",
        expected: approx(0.648317847, 9),
      },
    ],
    [
      "FTEST (legacy alias) matches F.TEST",
      {
        formula: "=FTEST({6;7;9;15;21},{20;28;31;38;40})",
        expected: approx(0.648317847, 9),
      },
    ],
    [
      "F.TEST returns #DIV/0! when one sample has fewer than two values",
      {
        formula: "=F.TEST({6},{20;28;31;38;40})",
        expected: err(ErrorType.DIV0),
      },
    ],
  ]);
});
