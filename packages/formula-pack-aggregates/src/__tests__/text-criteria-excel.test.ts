import {captureEvaluationClock} from "@msheet/core/temporal";
import {it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {runAuditCase} from "./harness";
for (const context of [{locale: "en-US", decimalSeparator: ".", thousandsSeparator: ",", text: "2.5"},
  {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".", dateOrderPreference: "dmy" as const, text: "2,5"}]) {
  const cells = {"0,0": context.text, "1,0": context.text === "2.5" ? "2,5" : "2.5", "2,0": 2.5,
    "3,0": "a", "4,0": true, "7,0": "TRUE", "8,0": "31/12/2022", "0,3": "a"};
  // loc21: B12 = DATE(YEAR(TODAY()),2,1), B13 is literal text.
  it.each([
    'COUNTIF(B12,"1-Feb")',
    'COUNTIF(B12,">=1-Feb")',
    'COUNTIF(B13,"1-Feb")',
  ])(`${context.locale} loc21 month-name partial-date criterion %s`, formula => runAuditCase({
    formula, cells: {"11,1": 46054, "12,1": "1-Feb"}, expected: 1,
    context: {...context, clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z"))},
  }));
  it(`${context.locale} month-name criteria use ctx.now for a different replay year`, () => runAuditCase({
    formula: 'COUNTIF(B12,">=1-Feb")', cells: {"11,1": 46054}, expected: 0,
    context: {...context, clock: captureEvaluationClock(new Date("2030-11-05T12:00:00Z"))},
  }));
  it.each([
    ['COUNTIF(A1:A3,"<3")', 1], ['SUMIFS(A1:A3,A1:A3,"<3")', 2.5],
    ['COUNTIF(A1:A3,"<=3")', 1], ['COUNTIF(A1:A3,">=2")', 1],
    ['COUNTIF(A1:A3,">2")', 1], ['SUMIF(A1:A3,">2")', 2.5],
    ['SUMIF(D1,"a",A1)', 0], ['AVERAGEIF(D1,"a",A1)', {kind: "error", error: ErrorType.DIV0}],
    ['SUMIFS(A1,D1,"a")', 0], ['AVERAGEIFS(A1,D1,"a")', {kind: "error", error: ErrorType.DIV0}],
    ['COUNTIF(A8,TRUE)', 0], ['COUNTIF(A5,TRUE)', 1], ['COUNTIF(A5,"TRUE")', 1], ['COUNTIF(A8,"TRUE")', 0], ['COUNTIFS(A8,TRUE)', 0],
    ['MAXIFS(A1:A3,A1:A3,">0")', 2.5], ['MINIFS(A1:A3,A1:A3,">0")', 2.5], ['AVERAGEIF(A1:A3,">0")', 2.5],
    ['COUNTIFS(A1:A3,"<3")', 1], ['AVERAGEIFS(A1:A3,A1:A3,">0")', 2.5],
    ['COUNTIF(A9,">1")', 0], ['COUNTIF(A9,"31/12/2022")', 1], ['COUNTIF(A1:A4,"<>a")', 3],
    [`COUNTIF(A1:A4,"<>${context.text}")`, 3], [`COUNTIFS(A1:A4,"<>${context.text}")`, 3],
    ['SUM(A1,1)', 1], ['MAX(A1:A3)', 2.5], ['AVERAGE(A1:A3)', 2.5], ['COUNT(A1:A3)', 1],
    ['SUMPRODUCT(A1:A3)', 2.5], ['SUMPRODUCT(--A1:A3)', {kind: "error", error: ErrorType.VALUE}],
  ] as const)(`${context.locale} Excel text criteria %s`, (formula, expected) => runAuditCase({formula, cells, context, expected}));

  it.each([
    [`COUNTIF(A1:A4,"=${context.text}")`,2], [`COUNTIF(A1:A4,"<>${context.text === "2.5" ? "2,5" : "2.5"}")`,3],
    [`SUMIF(A1:A3,"${context.text}")`,2.5], [`SUMIF(A1:A3,">=${context.text}")`,2.5],
    // loc19's numeric >= criterion excludes both reference-text rows.
    [`COUNTIF(A1:A3,">=${context.text}")`,1], [`COUNTIFS(A1:A3,">=${context.text}")`,1],
    [`COUNT("${context.text}",1)`,2], [`SUM("${context.text}",1)`,3.5], [`MAX("${context.text}",1)`,2.5],
    ['SUMPRODUCT(A1*1)',2.5], ['COUNT(A1:A3)',1],
  ] as const)(`${context.locale} locale criteria and aggregate conversion %s`, (formula,expected)=>runAuditCase({formula,cells,context,expected}));
  // loc19: numeric equality matches locale text plus the numeric cell.
  it.each([['COUNTIF(A1:A3,2.5)', 2], [`COUNTIF(A1:A3,"${context.text}")`, 2]] as const)
    (`${context.locale} loc19 numeric equality %s`, (formula, expected) => runAuditCase({formula, cells, context, expected}));

  for (const functionName of ["COUNTIF", "COUNTIFS"] as const) {
    it.each([
      ["<>TRUE", "A1:A6", 5], ["<>FALSE", "A1:A6", 5],
      ["<>TRUE", "A1:A2", 2], ["<>FALSE", "A1:A2", 2],
      ["<>TRUE", "A3", 0], ["<>FALSE", "A3", 1],
      ["<>TRUE", "A4", 1], ["<>FALSE", "A4", 0],
      ["<>TRUE", "A5:A6", 2], ["<>FALSE", "A5:A6", 2],
    ] as const)(`${context.locale} ${functionName} boolean inequality %s over %s`, (criterion, range, expected) =>
      runAuditCase({
        formula: `${functionName}(${range},"${criterion}")`,
        grid: [["TRUE"], ["FALSE"], [true], [false], [1], [0]],
        context, expected,
      }));
  }

  it.each([
    ["MAXIFS", "20"],
    ["MINIFS", "0.5"],
    ["MINIFS", "0,5"],
  ] as const)(`${context.locale} %s ignores result text %s with a separate matching criteria range`, (functionName, text) =>
    runAuditCase({
      formula: `${functionName}(A1:A2,B1:B2,"x")`,
      grid: [[text, "x"], [2.5, "x"]],
      context, expected: 2.5,
    }));
}

it("en-US concatenated numeric <> criterion counts every text cell", () => runAuditCase({
  formula: 'COUNTIF(A1:A4,"<>"&2.5)', grid: [["2.5"], ["2,5"], [2.5], ["a"]], expected: 3,
}));
it("probe concatenated numeric <> criterion counts every text cell", () => runAuditCase({
 formula: 'COUNTIF(A1:A4,"<>"&2.5)', grid:[["2,5"],["2.5"],[2.5],["a"]],
 context:{locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."},expected:3,
}));
