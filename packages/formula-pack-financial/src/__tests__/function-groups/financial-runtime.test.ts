import { describe, it } from "vitest";
import {
  ErrorType,
  approx,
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

const foundationCells = {
  "0,0": 0,
  "1,0": 0.05,
  "2,0": 0,
  "0,1": 10,
  "1,1": 5,
  "2,1": 0,
  "0,2": -100,
  "1,2": -100,
  "2,2": -100,
  "0,3": 0,
  "1,3": 100,
  "2,3": 200,
  "0,4": 0,
  "1,4": 1,
  "2,4": 0,
  "0,5": 1000,
  "1,5": 1000,
  "2,5": 1000,
  "0,6": 200,
  "1,6": 200,
  "2,6": -200,
  "0,7": 10,
  "1,7": 5,
  "2,7": 0,
  "0,8": 1,
  "1,8": 6,
  "2,8": 1,
  "0,9": 1.02,
  "1,9": 1.1,
  "2,9": 1.5,
  "0,10": 16,
  "1,10": 32,
  "2,10": 0.5,
  "0,11": 1.125,
  "1,11": 1.125,
  "2,11": 1.5,
  "0,12": 100,
  "1,12": 200,
  "2,12": 300,
  "0,13": 0.1,
  "2,13": 0.2,
  "0,14": 100,
  "1,14": 200,
  "2,14": 100,
};

const pvRow2 = -(
  -100 * 1.05 * ((1 - Math.pow(1.05, -5)) / 0.05)
  + 100 * Math.pow(1.05, -5)
);
const fvRow2 = -(
  -100 * 1.05 * ((Math.pow(1.05, 5) - 1) / 0.05)
  + 1000 * Math.pow(1.05, 5)
);
const pmtRow2 = -((1000 * Math.pow(1.05, 5) + 100) * 0.05)
  / ((1 + 0.05) * (Math.pow(1.05, 5) - 1));
const nperRow2 = Math.log(2) / Math.log(1.05);
const rriRow1 = Math.pow(2, 1 / 10) - 1;
const pvDefaultsRow2 = -(-100 * ((1 - Math.pow(1.05, -5)) / 0.05));

const depreciationCells = {
  "0,0": 1000000,
  "1,0": 1000,
  "2,0": 0,
  "0,1": 100000,
  "1,1": 100,
  "2,1": 0,
  "0,2": 6,
  "1,2": 5,
  "2,2": 5,
  "0,3": 1,
  "1,3": 6,
  "2,3": 1,
  "0,4": 7,
  "1,4": 12,
  "2,4": 12,
  "0,5": 2400,
  "1,5": 2400,
  "2,5": 2400,
  "0,6": 300,
  "1,6": 300,
  "2,6": 300,
  "0,7": 3650,
  "1,7": 10,
  "2,7": 10,
  "0,8": 1,
  "1,8": 10,
  "2,8": 0,
  "0,9": 0,
  "1,9": 0,
  "2,9": 6,
  "0,10": 1,
  "1,10": 0.875,
  "2,10": 10,
  "0,11": 2,
  "1,11": 1.5,
  "2,11": 2,
  "0,12": true,
};

const followOnCells = {
  "0,0": 0.1 / 12,
  "1,0": 0.05,
  "2,0": 0,
  "0,1": 1,
  "1,1": 0,
  "2,1": 1,
  "0,2": 24,
  "1,2": 12,
  "2,2": 10,
  "0,3": 2000,
  "1,3": 1000,
  "2,3": 1000,
  "0,4": 0.05,
  "1,4": 0.1 / 12,
  "2,4": 0,
  "0,5": 1,
  "1,5": 1,
  "2,5": 1,
  "0,6": 10,
  "1,6": 36,
  "2,6": 10,
  "0,7": 1000,
  "1,7": 8000,
  "2,7": 1000,
  "0,8": 0,
  "1,8": 0,
  "2,8": 0,
  "0,9": 1,
  "1,9": 0,
  "2,9": 0,
  "0,10": 0.05,
  "1,10": 0.05,
  "2,10": 0.05,
  "0,11": 1,
  "1,11": 6,
  "2,11": 1,
  "0,12": 10,
  "1,12": 6,
  "2,12": 0,
  "0,13": 1000,
  "1,13": 200,
  "2,13": 100,
  "0,14": 0.0525,
  "1,14": 0.1,
  "2,14": true,
  "0,15": 4,
  "1,15": 12,
  "2,15": 4,
  "0,16": 0.05354266737075819,
  "1,16": 0.10471306744129683,
  "2,16": "oops",
  "0,17": 4,
  "1,17": 12,
  "2,17": 4,
  "0,18": 0.1,
  "1,18": 0.05,
  "2,18": true,
  "0,19": 100,
  "1,19": 100,
  "2,19": 100,
  "0,20": 121,
  "1,20": 110.25,
  "2,20": 121,
};

describe("financial runtime regression coverage", () => {
  describe("foundations", () => {
    runCases([
      ["lifts PV over arrays", {
        formula: "=PV(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)",
        cells: foundationCells,
        expected: matrix([[1000], [approx(pvRow2)], [-200]]),
      }],
      ["lifts FV over arrays", {
        formula: "=FV(A1:A3,B1:B3,C1:C3,F1:F3,E1:E3)",
        cells: foundationCells,
        expected: matrix([[0], [approx(fvRow2)], [-1000]]),
      }],
      ["lifts PMT over arrays with per-cell errors", {
        formula: "=PMT(A1:A3,B1:B3,F1:F3,D1:D3,E1:E3)",
        cells: foundationCells,
        expected: matrix([[-100], [approx(pmtRow2)], [err(ErrorType.DIV0)]]),
      }],
      ["lifts NPER over arrays", {
        formula: "=NPER(A1:A3,C1:C3,F1:F3,D1:D3,E1:E3)",
        cells: foundationCells,
        expected: matrix([[10], [approx(nperRow2)], [12]]),
      }],
      ["lifts RRI over arrays with per-cell errors", {
        formula: "=RRI(B1:B3,O1:O3,G1:G3)",
        cells: foundationCells,
        expected: matrix([[approx(rriRow1)], [0], [err(ErrorType.NUM)]]),
      }],
      ["lifts SLN over arrays with per-cell errors", {
        formula: "=SLN(30000,7500,H1:H3)",
        cells: foundationCells,
        expected: matrix([[2250], [4500], [err(ErrorType.DIV0)]]),
      }],
      ["lifts SYD over arrays with per-cell errors", {
        formula: "=SYD(30000,7500,H1:H3,I1:I3)",
        cells: foundationCells,
        expected: matrix([[approx(4090.909090909091)], [err(ErrorType.NUM)], [err(ErrorType.NUM)]]),
      }],
      ["lifts DOLLARDE over arrays with per-cell errors", {
        formula: "=DOLLARDE(J1:J3,K1:K3)",
        cells: foundationCells,
        expected: matrix([[1.125], [1.3125], [err(ErrorType.DIV0)]]),
      }],
      ["lifts DOLLARFR over arrays with per-cell errors", {
        formula: "=DOLLARFR(L1:L3,K1:K3)",
        cells: foundationCells,
        expected: matrix([[1.02], [1.04], [err(ErrorType.DIV0)]]),
      }],
      ["lifts FVSCHEDULE principal while keeping schedules aggregate", {
        formula: "=FVSCHEDULE(M1:M3,N1:N3)",
        cells: foundationCells,
        expected: matrix([[132], [264], [396]]),
      }],
      ["fills omitted PV defaults when lifting arrays", {
        formula: "=PV(A1:A3,B1:B3,C1:C3)",
        cells: {
          "0,0": 0,
          "1,0": 0.05,
          "2,0": 0,
          "0,1": 10,
          "1,1": 5,
          "2,1": 0,
          "0,2": -100,
          "1,2": -100,
          "2,2": -100,
        },
        expected: matrix([[1000], [approx(pvDefaultsRow2)], [0]]),
      }],
    ]);
  });

  describe("depreciation", () => {
    runCases([
      ["lifts DB over arrays with per-cell errors", {
        formula: "=DB(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)",
        cells: depreciationCells,
        expected: matrix([[approx(186083.33333333334)], [err(ErrorType.NUM)], [0]]),
      }],
      ["lifts DDB over arrays with omitted defaults", {
        formula: "=DDB(F1:F3,G1:G3,H1:H3,I1:I3)",
        cells: depreciationCells,
        expected: matrix([[approx(1.3150684931506849)], [approx(22.122547200000042)], [err(ErrorType.NUM)]]),
      }],
      ["lifts VDB over arrays", {
        formula: "=VDB(F1:F3,G1:G3,H1:H3,J1:J3,K1:K3,L1:L3,M1)",
        cells: depreciationCells,
        expected: matrix([[approx(1.3150684931506849)], [approx(315)], [approx(329.1456000000001)]]),
      }],
    ]);
  });

  describe("TVM follow-ons", () => {
    runCases([
      ["lifts PPMT over arrays with strict per-cell validation", {
        formula: "=PPMT(A1:A3,B1:B3,C1:C3,D1:D3)",
        cells: followOnCells,
        expected: matrix([[approx(-75.62318600836664)], [err(ErrorType.NUM)], [-100]]),
      }],
      ["lifts IPMT over arrays", {
        formula: "=IPMT(E1:E3,F1:F3,G1:G3,H1:H3,I1:I3,J1:J3)",
        cells: followOnCells,
        expected: matrix([[0], [approx(-66.66666666666667)], [0]]),
      }],
      ["lifts ISPMT over arrays with per-cell errors", {
        formula: "=ISPMT(K1:K3,L1:L3,M1:M3,N1:N3)",
        cells: followOnCells,
        expected: matrix([[-45], [0], [err(ErrorType.DIV0)]]),
      }],
      ["lifts EFFECT over arrays with strict validation", {
        formula: "=EFFECT(O1:O3,P1:P3)",
        cells: followOnCells,
        expected: matrix([[approx(0.05354266737075819)], [approx(0.10471306744129683)], [err(ErrorType.VALUE)]]),
      }],
      ["lifts NOMINAL over arrays with strict validation", {
        formula: "=NOMINAL(Q1:Q3,R1:R3)",
        cells: followOnCells,
        expected: matrix([[approx(0.0525)], [approx(0.1)], [err(ErrorType.VALUE)]]),
      }],
      ["lifts PDURATION over arrays with strict validation", {
        formula: "=PDURATION(S1:S3,T1:T3,U1:U3)",
        cells: followOnCells,
        expected: matrix([[approx(2)], [approx(2)], [err(ErrorType.VALUE)]]),
      }],
      ["returns #VALUE! for mismatched lifted PV shapes", {
        formula: "=PV(A1:A2,B1:B3,-100)",
        cells: { "0,0": 0, "1,0": 0.05, "0,1": 10, "1,1": 5, "2,1": 3 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted SYD shapes", {
        formula: "=SYD(30000,7500,A1:A2,B1:B3)",
        cells: { "0,0": 0, "1,0": 0.05, "0,1": 10, "1,1": 5, "2,1": 3 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted DDB shapes", {
        formula: "=DDB(A1:A2,B1:B3,10,1)",
        cells: { "0,0": 0, "1,0": 0.05, "0,1": 10, "1,1": 5, "2,1": 3 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted EFFECT shapes", {
        formula: "=EFFECT(A1:A2,B1:B3)",
        cells: { "0,0": 0, "1,0": 0.05, "0,1": 10, "1,1": 5, "2,1": 3 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted PPMT shapes", {
        formula: "=PPMT(A1:A2,B1:B3,24,2000)",
        cells: { "0,0": 0, "1,0": 0.05, "0,1": 10, "1,1": 5, "2,1": 3 },
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });
});
