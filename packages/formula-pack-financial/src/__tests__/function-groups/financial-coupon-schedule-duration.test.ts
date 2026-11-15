import { describe, it } from "vitest";
import {
  approx,
  dateSerial,
  ErrorType,
  err,
  runAuditCase,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 36 financial coupon schedule / duration", () => {
  runCases([
    [
      "COUPDAYBS returns days from prev coupon to settlement (MS example)",
      {
        formula: "=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)",
        expected: 71,
      },
    ],
    [
      "COUPDAYBS rejects frequency=3 with #NUM!",
      {
        formula: "=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),3,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "COUPDAYBS rejects settlement >= maturity with #NUM!",
      {
        formula: "=COUPDAYBS(DATE(2011,11,15),DATE(2011,1,25),2,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "COUPDAYBS basis 0 follows NASD 30/360 month-end rules rather than European 30/360",
      {
        formula: "=COUPDAYBS(DATE(2022,3,31),DATE(2022,8,31),2,0)",
        expected: 31, // COUP-EOM rule 2: February start adjustment follows end-day test.
      },
    ],
    [
      "COUPDAYS returns actual/actual period length 181 (MS example)",
      {
        formula: "=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)",
        expected: 181,
      },
    ],
    [
      "COUPDAYS returns canonical 360/frequency for 30/360 basis 0",
      {
        formula: "=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,0)",
        expected: 180,
      },
    ],
    [
      "COUPDAYS rejects basis > 4 with #NUM!",
      {
        formula: "=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,5)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "COUPDAYSNC returns days from settlement to next coupon (MS example)",
      {
        formula: "=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)",
        expected: 110,
      },
    ],
    [
      "COUPDAYSNC rejects basis = -1 with #NUM!",
      {
        formula: "=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "COUPDAYSNC basis 0 keeps the NASD month-end complement of COUPDAYBS",
      {
        formula: "=COUPDAYSNC(DATE(2022,3,31),DATE(2022,8,31),2,0)",
        expected: 149, // COUP-EOM rule 2: 180 minus COUPDAYBS (31).
      },
    ],
    [
      "COUPNCD returns next coupon date serial (MS example)",
      {
        formula: "=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)",
        expected: dateSerial(2011, 5, 15),
      },
    ],
    [
      "COUPNCD rejects frequency=0 with #NUM!",
      {
        formula: "=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),0,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "COUPPCD returns previous coupon date serial (MS example)",
      {
        formula: "=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)",
        expected: dateSerial(2010, 11, 15),
      },
    ],
    [
      "COUPPCD rejects basis=7 with #NUM!",
      {
        formula: "=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,7)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "COUPNUM returns 4 coupons between settlement and maturity (MS example)",
      {
        formula: "=COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)",
        expected: 4,
      },
    ],
    [
      "COUPNUM returns 2 coupons under annual frequency",
      {
        formula: "=COUPNUM(DATE(2007,1,25),DATE(2008,11,15),1,1)",
        expected: 2,
      },
    ],
    [
      "COUPNUM rejects settlement >= maturity with #NUM!",
      {
        formula: "=COUPNUM(DATE(2008,11,15),DATE(2007,1,25),2,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DURATION matches MS example for long-dated bond",
      {
        formula: "=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)",
        expected: approx(10.9191453, 7),
      },
    ],
    [
      "DURATION rejects negative yield with #NUM!",
      {
        formula: "=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,-0.01,2,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DURATION rejects negative coupon with #NUM!",
      {
        formula: "=DURATION(DATE(2018,7,1),DATE(2048,1,1),-0.01,0.09,2,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DURATION rejects frequency=3 with #NUM!",
      {
        formula: "=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,3,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "MDURATION matches MS example (~5.736)",
      {
        formula: "=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)",
        expected: approx(5.736, 3),
      },
    ],
    [
      "MDURATION rejects settlement >= maturity with #NUM!",
      {
        formula: "=MDURATION(DATE(2016,1,1),DATE(2008,1,1),0.08,0.09,2,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "MDURATION rejects basis=5 with #NUM!",
      {
        formula: "=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,5)",
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});
