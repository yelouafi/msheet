import {expect, it} from "vitest";
import {runAuditCase, approx, err, ErrorType} from "./harness";

// Excel for Mac, 1900 date system; literals transcribed from the EPOCH-b reviewed oracle.
const EXCEL_FINANCIAL_CASES = [
  ["COUPPCD(40,397,2,0)", 31],
  ["COUPNCD(40,397,2,0)", 213],
  ["COUPDAYS(40,397,2,0)", 180],
  ["COUPDAYBS(40,397,2,0)", 9],
  ["COUPDAYSNC(40,397,2,0)", 171],
  ["COUPNUM(40,397,2,0)", 2],
  ["COUPPCD(70,425,2,0)", 59],
  ["COUPDAYBS(70,425,2,0)", 10],
  ["COUPPCD(40,397,2,1)", 31],
  ["COUPNCD(40,397,2,1)", 213],
  ["COUPDAYS(40,397,2,1)", 182],
  ["COUPDAYBS(40,397,2,1)", 9],
  ["COUPDAYSNC(40,397,2,1)", 173],
  ["COUPNUM(40,397,2,1)", 2],
  ["COUPPCD(70,425,2,1)", 59],
  ["COUPDAYBS(70,425,2,1)", 11],
  ["COUPPCD(40,397,2,4)", 31],
  ["COUPNCD(40,397,2,4)", 213],
  ["COUPDAYS(40,397,2,4)", 180],
  ["COUPDAYBS(40,397,2,4)", 9],
  ["COUPDAYSNC(40,397,2,4)", 171],
  ["COUPNUM(40,397,2,4)", 2],
  ["COUPPCD(70,425,2,4)", 59],
  ["COUPDAYBS(70,425,2,4)", 12],
  ["ACCRINTM(1,70,0.1,1000,1)", approx(18.9041096, 7)],
  ["ACCRINTM(1,70,0.1,1000,0)", approx(19.1666667, 7)],
  ["ACCRINT(40,200,150,0.1,1000,2,0)", approx(30.5555556, 7)],
  ["ACCRINT(61,200,150,0.1,1000,2,0)", approx(24.4444444, 7)],
  ["ACCRINT(40,213,70,0.1,1000,2,1)", approx(8.24175824, 8)],
  ["ACCRINT(31,213,40,0.1,1000,2,1)", approx(2.47252747, 8)],
  ["ACCRINT(100,200,150,0.1,1000,2,0)", approx(13.8888889, 7)],
  ["DISC(40,400,97,100,1)", approx(0.03041667, 8)],
  ["DISC(40,400,97,100,0)", approx(0.03050847, 8)],
  ["TBILLPRICE(40,100,0.05)", approx(99.1666667, 7)],
  ["YIELDDISC(40,100,97,100,1)", approx(0.18814433, 8)],
  ["PRICE(40,397,0.05,0.06,100,2,1)", approx(99.0645161, 7)],
  ["DURATION(40,397,0.05,0.06,2,1)", approx(0.96302157, 8)],
  ["AMORLINC(1000,40,400,100,1,0.1,1)", 100],
  ["AMORDEGRC(1000,40,400,100,1,0.1,1)", 188],
] as const;
it("pins EXCEL_FINANCIAL_CASES collection", () => expect(EXCEL_FINANCIAL_CASES).toHaveLength(39));
it.each(EXCEL_FINANCIAL_CASES)("EXCEL_FINANCIAL_CASES %s", (formula, expected) => runAuditCase({formula, expected}));

const HEAD_MODERN = [
  // Spec conflict: Excel oracle says 99.6838968, but all dates are >= 61.
  // Preserve HEAD's long odd-last pricing algorithm in this calendar-only slice.
  ["ODDLPRICE(400,500,200,0.05,0.06,100,2,1)", 97.22089946689684],
  ["COUPNCD(DATE(2022,3,10),DATE(2023,2,28),2,0)", 44804], // COUP-EOM rule 1
  ["COUPNCD(DATE(2022,10,1),DATE(2023,6,30),2,0)", 44926], // COUP-EOM rule 1
  ["PRICEDISC(45000,45500,0.05,100,1)", 93.16005471956224],
  ["COUPDAYBS(45744,47057,1,0)", 148],
  ["COUPDAYS(45744,47057,1,0)", 360],
  ["COUPDAYSNC(45744,47057,1,0)", 212],
  ["COUPNCD(45744,47057,1,0)", 45961],
  ["COUPPCD(45744,47057,1,0)", 45596],
  ["COUPNUM(45744,47057,1,0)", 4],
  ["ACCRINT(45444,45844,45744,0.1,1000,1,0)", 82.5],
  ["ACCRINTM(45744,47057,0.1,1000,0)", 359.1666666666667],
  ["DISC(45744,47057,97,100,0)", 0.008352668213457076],
  ["PRICE(45744,47057,0.05,0.06,100,1,0)", 96.81975217616863],
  ["YIELD(45744,47057,0.05,97,100,1,0)", 0.059416329650983195],
  ["DURATION(45744,47057,0.05,0.06,1,0)", 3.3066178574191007],
  ["MDURATION(45744,47057,0.05,0.06,1,0)", 3.119450808885944],
  ["PRICEMAT(45744,47057,45444,0.05,0.06,0)", 96.31377690936515],
  ["AMORLINC(1000,45744,47057,100,0,0.1,0)", 359.1666666666667],
  ["AMORDEGRC(1000,45744,47057,100,0,0.1,0)", 450],
  ["ODDFPRICE(45744,47422,45644,45944,0.05,0.06,100,1,0)", 95.3903950980542],
  ["ODDLPRICE(45744,47057,45544,0.05,0.06,100,1,0)", 96.09752995394643],
] as const;
it("pins HEAD_MODERN collection", () => expect(HEAD_MODERN).toHaveLength(22));
it.each(HEAD_MODERN)("HEAD_MODERN %s", (formula, expected) => runAuditCase({formula, expected}));

const HEAD_RANGE = [
  ["DISC(100000000,100025569,97,100,1)", err(ErrorType.NUM)],
  ["DISC(-99974431,-99974000,97,100,1)", err(ErrorType.NUM)],
  ["INTRATE(100000000,100025569,97,100,1)", err(ErrorType.NUM)],
  ["RECEIVED(100000000,100025569,100,0.01,1)", err(ErrorType.NUM)],
  ["PRICEDISC(100000000,100025569,0.01,100,1)", err(ErrorType.NUM)],
  ["YIELDDISC(100000000,100025569,97,100,1)", err(ErrorType.NUM)],
  ["ACCRINTM(100000000,100025569,0.1,1000,1)", err(ErrorType.NUM)],
  ["PRICEMAT(100000000,100025569,99999000,0.05,0.06,1)", err(ErrorType.NUM)],
  ["YIELDMAT(100000000,100025569,99999000,0.05,97,1)", err(ErrorType.NUM)],
  ["AMORLINC(1000,100000000,100025569,100,0,0.001,1)", err(ErrorType.NUM)],
  ["AMORDEGRC(1000,100000000,100025569,100,0,0.001,1)", err(ErrorType.NUM)],
  ["COUPNCD(1,1E+10,2,0)", err(ErrorType.NUM)],
  ["DISC(1,1E+10,97,100,2)", err(ErrorType.NUM)],
] as const;
it("pins HEAD_RANGE collection", () => expect(HEAD_RANGE).toHaveLength(13));
it.each(HEAD_RANGE)("HEAD_RANGE %s", (formula, expected) => runAuditCase({formula, expected}));

const CONTINUOUS_CASES = [
  ["ACCRINT(1,200,150,0.1,1000,2,0)", approx(41.1111111, 7)],
] as const;
it("pins CONTINUOUS_CASES collection", () => expect(CONTINUOUS_CASES).toHaveLength(1));
it.each(CONTINUOUS_CASES)("CONTINUOUS_CASES %s", (formula, expected) => runAuditCase({formula, expected}));
