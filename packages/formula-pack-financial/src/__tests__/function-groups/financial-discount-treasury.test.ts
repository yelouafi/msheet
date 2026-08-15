import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 32 financial discount / treasury", () => {
  runCases([
    [
      "DISC returns the discount rate for a long-dated bond (basis 1)",
      {
        formula: "=DISC(DATE(2018,7,1),DATE(2048,1,1),97.975,100,1)",
        expected: approx(0.00068638, 8),
      },
    ],
    [
      "DISC rejects pr <= 0 with #NUM!",
      {
        formula: "=DISC(DATE(2018,7,1),DATE(2048,1,1),0,100,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DISC rejects redemption <= 0 with #NUM!",
      {
        formula: "=DISC(DATE(2018,7,1),DATE(2048,1,1),97,0,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DISC rejects settlement >= maturity with #NUM!",
      {
        formula: "=DISC(DATE(2048,1,1),DATE(2018,7,1),97,100,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DISC rejects basis > 4 with #NUM!",
      {
        formula: "=DISC(DATE(2018,7,1),DATE(2048,1,1),97,100,5)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DISC rejects basis < 0 with #NUM!",
      {
        formula: "=DISC(DATE(2018,7,1),DATE(2048,1,1),97,100,-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DISC rejects TRUE pr argument with #VALUE!",
      {
        formula: "=DISC(DATE(2018,7,1),DATE(2048,1,1),TRUE,100,1)",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "INTRATE returns the rate from MS example",
      {
        formula: "=INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)",
        expected: approx(0.05768, 5),
      },
    ],
    [
      "INTRATE rejects investment <= 0 with #NUM!",
      {
        formula: "=INTRATE(DATE(2008,2,15),DATE(2008,5,15),0,1014420,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "INTRATE rejects redemption <= 0 with #NUM!",
      {
        formula: "=INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,0,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "INTRATE rejects settlement >= maturity with #NUM!",
      {
        formula: "=INTRATE(DATE(2008,5,15),DATE(2008,2,15),1000000,1014420,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "RECEIVED returns the maturity amount from MS example",
      {
        formula: "=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)",
        expected: approx(1014584.65, 2),
      },
    ],
    [
      "RECEIVED rejects invalid basis > 4 with #NUM!",
      {
        formula: "=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,7)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "RECEIVED rejects discount <= 0 with #NUM!",
      {
        formula: "=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "PRICEDISC returns the price from MS example",
      {
        formula: "=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)",
        expected: approx(99.795833333, 9),
      },
    ],
    [
      "PRICEDISC rejects discount <= 0 with #NUM!",
      {
        formula: "=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0,100,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "PRICEDISC rejects redemption <= 0 with #NUM!",
      {
        formula: "=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,0,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "YIELDDISC returns the yield from MS example",
      {
        formula: "=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)",
        expected: approx(0.05282257, 8),
      },
    ],
    [
      "YIELDDISC rejects pr <= 0 with #NUM!",
      {
        formula: "=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),0,100,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "YIELDDISC rejects redemption <= 0 with #NUM!",
      {
        formula: "=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,0,2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLEQ returns the bond-equivalent yield from MS example",
      {
        formula: "=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)",
        expected: approx(0.09415149, 8),
      },
    ],
    [
      "TBILLEQ rejects discount <= 0 with #NUM!",
      {
        formula: "=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLEQ rejects a maturity more than one year after settlement with #NUM!",
      {
        formula: "=TBILLEQ(DATE(2008,3,31),DATE(2009,6,1),0.0914)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLEQ rejects settlement >= maturity with #NUM!",
      {
        formula: "=TBILLEQ(DATE(2008,6,1),DATE(2008,3,31),0.0914)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLPRICE returns the price from MS example",
      {
        formula: "=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)",
        expected: approx(98.45, 2),
      },
    ],
    [
      "TBILLPRICE rejects discount <= 0 with #NUM!",
      {
        formula: "=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLPRICE rejects a maturity more than one year after settlement with #NUM!",
      {
        formula: "=TBILLPRICE(DATE(2008,3,31),DATE(2009,6,1),0.09)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLYIELD returns the yield from MS example",
      {
        formula: "=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)",
        expected: approx(0.091417, 6),
      },
    ],
    [
      "TBILLYIELD rejects pr <= 0 with #NUM!",
      {
        formula: "=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLYIELD rejects settlement >= maturity with #NUM!",
      {
        formula: "=TBILLYIELD(DATE(2008,6,1),DATE(2008,3,31),98.45)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "TBILLYIELD rejects a TRUE price argument with #VALUE!",
      {
        formula: "=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),TRUE)",
        expected: err(ErrorType.VALUE),
      },
    ],
  ]);
});
