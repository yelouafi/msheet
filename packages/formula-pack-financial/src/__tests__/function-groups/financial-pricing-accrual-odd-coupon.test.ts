import {expectOddCouponExcel} from "../odd-coupon-test-utils";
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
    it(description, () => {
      if (/^=?ODD[FL](PRICE|YIELD)\(/.test(spec.formula) && typeof spec.expected === "number") {
        expectOddCouponExcel(spec.formula, spec.expected);
      } else runAuditCase(spec);
    });
  });
}

describe("conformity audit: batch 39 financial pricing / accrual / odd-coupon", () => {
  runCases([
    // ACCRINT
    [
      "ACCRINT returns MS example accrued interest (basis 0, from issue)",
      {
        formula: "=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,TRUE)",
        expected: approx(16.66667, 5),
      },
    ],
    [
      "ACCRINT with calc_method FALSE and settlement after first_interest retains the partial issue period",
      {
        formula: "=ACCRINT(DATE(2008,3,1),DATE(2008,5,1),DATE(2008,8,1),0.1,1000,2,0,FALSE)",
        expected: approx(41.6666667, 5),
      },
    ],
    [
      "ACCRINT allows default basis before calc_method",
      {
        formula: "=ACCRINT(DATE(2008,3,1),DATE(2008,5,1),DATE(2008,8,1),0.1,1000,2,,FALSE)",
        expected: approx(41.6666667, 5),
      },
    ],
    [
      "ACCRINT rejects issue >= settlement with #NUM!",
      {
        formula: "=ACCRINT(DATE(2008,5,1),DATE(2008,8,31),DATE(2008,3,1),0.1,1000,2,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "ACCRINT rejects rate <= 0 with #NUM!",
      {
        formula: "=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0,1000,2,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "ACCRINT rejects frequency = 3 with #NUM!",
      {
        formula: "=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,3,0,TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "ACCRINT basis 1 long first coupon uses quasi-coupon accrual instead of simple YEARFRAC",
      {
        formula: "=ACCRINT(DATE(2007,1,1),DATE(2007,9,1),DATE(2007,8,1),0.1,1000,2,1,TRUE)",
        expected: approx(57.8744295, 6),
      },
    ],
    [
      "ACCRINT basis 1 with calc_method FALSE uses the first-period denominator after first_interest",
      {
        formula: "=ACCRINT(DATE(2007,1,1),DATE(2007,4,1),DATE(2007,8,1),0.1,1000,2,1,FALSE)",
        expected: approx(58.2417582, 6),
      },
    ],
    [
      "ACCRINT basis 1 with calc_method TRUE includes both the odd first stub and later regular accrual",
      {
        formula: "=ACCRINT(DATE(2007,1,1),DATE(2007,4,1),DATE(2007,8,1),0.1,1000,2,1,TRUE)",
        expected: approx(58.2417582, 6),
      },
    ],
    [
      "ACCRINT defaults calc_method to TRUE when settlement is after first_interest",
      {
        formula: "=ACCRINT(DATE(2007,1,1),DATE(2007,4,1),DATE(2007,8,1),0.1,1000,2,1)",
        expected: approx(58.2417582, 6),
      },
    ],
    [
      "ACCRINT with settlement equal to first_interest still accrues from issue even when calc_method is FALSE",
      {
        formula: "=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,8,31),0.1,1000,2,0,FALSE)",
        expected: approx(50, 6),
      },
    ],
    [
      "ACCRINT basis 1 with calc_method FALSE includes the partial issue piece at the next coupon date",
      {
        formula: "=ACCRINT(DATE(2007,1,1),DATE(2007,4,1),DATE(2007,10,1),0.1,1000,2,1,FALSE)",
        expected: approx(75, 6),
      },
    ],
    [
      "ACCRINT collapses range arguments to the top-left cell under scalar array semantics",
      {
        formula: "=ACCRINT(A1:B2,DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,TRUE)",
        grid: [
          [dateSerial(2008, 3, 1), dateSerial(1999, 1, 1)],
          [dateSerial(2099, 1, 1), dateSerial(2099, 1, 1)],
        ],
        expected: approx(16.66667, 5),
      },
    ],
    // ACCRINTM
    [
      "ACCRINTM returns MS example accrued interest at maturity (basis 3)",
      {
        formula: "=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)",
        expected: approx(20.54795, 5),
      },
    ],
    [
      "ACCRINTM default basis 0 accrues under 30/360",
      {
        formula: "=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000)",
        expected: approx(20.555556, 6),
      },
    ],
    [
      "ACCRINTM rejects issue >= settlement with #NUM!",
      {
        formula: "=ACCRINTM(DATE(2008,6,15),DATE(2008,4,1),0.1,1000)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "ACCRINTM rejects par <= 0 with #NUM!",
      {
        formula: "=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,0,3)",
        expected: err(ErrorType.NUM),
      },
    ],
    // PRICE
    [
      "PRICE returns MS example price for a 9.75-year semiannual bond",
      {
        formula: "=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)",
        expected: approx(94.63436, 5),
      },
    ],
    [
      "PRICE rejects frequency = 3 with #NUM!",
      {
        formula: "=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,3,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "PRICE rejects redemption <= 0 with #NUM!",
      {
        formula: "=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,0,2,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "PRICE rejects settlement >= maturity with #NUM!",
      {
        formula: "=PRICE(DATE(2017,11,15),DATE(2008,2,15),0.0575,0.065,100,2,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // YIELD
    [
      "YIELD returns MS example yield for a periodic-interest bond",
      {
        formula: "=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)",
        expected: approx(0.065, 4),
      },
    ],
    [
      "YIELD round-trips with PRICE to solver tolerance",
      {
        formula: "=YIELD(DATE(2008,2,15),DATE(2017,11,15),0.0575,PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0),100,2,0)",
        expected: approx(0.065, 5),
      },
    ],
    [
      "YIELD rejects pr <= 0 with #NUM!",
      {
        formula: "=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,0,100,2,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "YIELD rejects frequency = 5 with #NUM!",
      {
        formula: "=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95,100,5,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // PRICEMAT
    [
      "PRICEMAT returns MS example price for interest-at-maturity security",
      {
        formula: "=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)",
        expected: approx(99.98, 2),
      },
    ],
    [
      "PRICEMAT rejects rate < 0 with #NUM!",
      {
        formula: "=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),-0.01,0.061,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "PRICEMAT rejects issue >= settlement with #NUM!",
      {
        formula: "=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2008,2,15),0.061,0.061,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // YIELDMAT
    [
      "YIELDMAT returns MS example yield for interest-at-maturity security",
      {
        formula: "=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)",
        expected: approx(0.0610, 4),
      },
    ],
    [
      "YIELDMAT rejects pr <= 0 with #NUM!",
      {
        formula: "=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,0,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "YIELDMAT rejects issue >= settlement with #NUM!",
      {
        formula: "=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2008,3,16),0.0625,100.0123,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // ODDFPRICE
    [
      "ODDFPRICE returns MS example price for short odd-first-coupon bond",
      {
        formula: "=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)",
        expected: 113.597717474079,
      },
    ],
    [
      "ODDFPRICE rejects issue >= settlement with #NUM!",
      {
        formula: "=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,11,12),DATE(2009,3,1),0.0785,0.0625,100,2,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "ODDFPRICE rejects frequency = 3 with #NUM!",
      {
        formula: "=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,3,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    // ODDFYIELD
    [
      "ODDFYIELD round-trips with ODDFPRICE to solver tolerance",
      {
        formula: "=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1),100,2,1)",
        expected: 0.0625,
      },
    ],
    [
      "ODDFYIELD rejects pr <= 0 with #NUM!",
      {
        formula: "=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,0,100,2,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // ODDLPRICE
    [
      "ODDLPRICE returns short odd-last-coupon price consistent with MS example",
      {
        formula: "=ODDLPRICE(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,0.04519,100,2,0)",
        expected: 99.875034288733,
      },
    ],
    [
      "ODDLPRICE rejects last_interest >= settlement with #NUM!",
      {
        formula: "=ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2008,2,8),0.0375,0.0405,100,2,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // ODDLYIELD
    [
      "ODDLYIELD returns MS example yield for short odd-last-coupon bond",
      {
        formula: "=ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)",
        expected: 0.045192235629,
      },
    ],
    [
      "ODDLYIELD rejects pr <= 0 with #NUM!",
      {
        formula: "=ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,0,100,2,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    // AMORDEGRC
    [
      "AMORDEGRC returns MS example period-1 depreciation (coefficient 2.5)",
      {
        formula: "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)",
        expected: approx(776, 0),
      },
    ],
    [
      "AMORDEGRC rejects rate implying life in (4,5) coefficient gap",
      {
        formula: "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.25,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "AMORDEGRC rejects date_purchased > first_period with #NUM!",
      {
        formula: "=AMORDEGRC(2400,DATE(2009,1,1),DATE(2008,12,31),300,1,0.15,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "AMORDEGRC applies the 50 percent penultimate-period acceleration before the final write-down",
      {
        formula: "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),301,4,0.15,1)",
        expected: approx(103, 0),
      },
    ],
    [
      "AMORDEGRC applies the 100 percent final-period acceleration to the remaining depreciable value",
      {
        formula: "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),301,5,0.15,1)",
        expected: approx(103, 0),
      },
    ],
    // AMORLINC
    [
      "AMORLINC returns MS example period-1 linear depreciation",
      {
        formula: "=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)",
        expected: approx(360, 0),
      },
    ],
    [
      "AMORLINC period 0 returns prorated first-period amount",
      {
        formula: "=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,0,0.15,1)",
        expected: approx(131.803, 3),
      },
    ],
    [
      "AMORLINC rejects date_purchased > first_period with #NUM!",
      {
        formula: "=AMORLINC(2400,DATE(2008,12,31),DATE(2008,8,19),300,1,0.15,1)",
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});
