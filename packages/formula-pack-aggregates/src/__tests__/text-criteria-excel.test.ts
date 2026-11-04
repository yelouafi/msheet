import {it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {runAuditCase} from "./harness";
for (const context of [{locale: "en-US", decimalSeparator: ".", thousandsSeparator: ",", text: "2.5"},
  {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " ", text: "2,5"}]) {
  const cells = {"0,0": context.text, "1,0": context.text === "2.5" ? "2,5" : "2.5", "2,0": 2.5,
    "3,0": "a", "4,0": true, "7,0": "TRUE", "8,0": "31/12/2022", "0,3": "a"};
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
  // Preserve equality parsing for L2: currently both canonical locale text and the number match.
  it.each([['COUNTIF(A1:A3,2.5)', context.locale === "fr-FR" ? 3 : 2], [`COUNTIF(A1:A3,"${context.text}")`, 2]] as const)
    (`${context.locale} preserves L2 equality baseline %s`, (formula, expected) => runAuditCase({formula, cells, context, expected}));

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
// L2: fr-FR COUNTIF(A1:A4,"<>"&2.5) needs locale number-to-text (2,5).
