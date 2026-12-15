import {it} from "vitest";
import {runAuditCase, approx, err, matrix, ErrorType} from "./harness";

// Logical parameters discovered while tracing L0b: distribution cumulative and
// regression const/stats flags follow the specified single-condition rule.
// All text-flag rows below are rule-derived, unprobed.
const distributions = [
  'BINOM.DIST(0,1,0.5,FLAG)', 'EXPON.DIST(0,1,FLAG)', 'NORM.S.DIST(0,FLAG)',
  'NORM.DIST(0,0,1,FLAG)', 'POISSON.DIST(0,1,FLAG)', 'GAMMA.DIST(1,1,1,FLAG)',
  'BETA.DIST(0.5,1,1,FLAG)', 'CHISQ.DIST(1,1,FLAG)', 'F.DIST(1,1,1,FLAG)',
  'T.DIST(0,1,FLAG)', 'LOGNORM.DIST(1,0,1,FLAG)', 'HYPGEOM.DIST(1,1,1,2,FLAG)',
  'NEGBINOM.DIST(0,1,0.5,FLAG)', 'WEIBULL.DIST(1,1,1,FLAG)',
];
it.each(distributions)("coerces distribution logical flag: %s", formula => {
  runAuditCase({formula: formula.replace('FLAG', '"a"'), expected: err(ErrorType.VALUE)});
  runAuditCase({formula: formula.replace('FLAG', '""'), expected: err(ErrorType.VALUE)});
  runAuditCase({formula: formula.replace('FLAG', '"1"'), expected: err(ErrorType.VALUE)});
  runAuditCase({formula: formula.replace('FLAG', '{#N/A}'), expected: matrix([[err(ErrorType.NA)]])});
});
it.each([
  ['=EXPON.DIST(0,1,"FALSE")', 1], ['=EXPON.DIST(0,1,"TRUE")', 0],
  ['=LINEST({2;4},{1;2},"")', err(ErrorType.VALUE)],
  ['=LINEST({2;4},{1;2},TRUE,"")', err(ErrorType.VALUE)],
  ['=LOGEST({2;4},{1;2},"")', err(ErrorType.VALUE)],
  ['=LOGEST({2;4},{1;2},TRUE,"")', err(ErrorType.VALUE)],
  ['=TREND({2;4},{1;2},3,"")', err(ErrorType.VALUE)],
  ['=GROWTH({2;4},{1;2},3,"")', err(ErrorType.VALUE)],
  ['=TREND({2;4},{1;2},3,{#N/A,TRUE})', err(ErrorType.NA)],
  ['=LINEST({2;4},{1;2},"FALSE")', matrix([[2,0]])],
] as const)("coerces regression/distribution flag %s", (formula, expected) => runAuditCase({formula, expected}));

// rule-derived, unprobed: each pair distinguishes cumulative from density/mass.
it.each([
  ['BINOM.DIST(1,2,0.5,FLAG)', 0.75, 0.5],
  ['EXPON.DIST(0,1,FLAG)', 0, 1],
  ['NORM.S.DIST(0,FLAG)', 0.5, 0.3989422804014327],
  ['NORM.DIST(0,0,2,FLAG)', 0.5, 0.19947114020071635],
  ['POISSON.DIST(1,1,FLAG)', 0.7357588823428847, 0.36787944117144233],
  ['GAMMA.DIST(1,1,1,FLAG)', 0.6321205588285577, 0.36787944117144233],
  ['BETA.DIST(0.5,1,1,FLAG)', 0.5, 1],
  ['CHISQ.DIST(2,2,FLAG)', 0.6321205588285577, 0.18393972058572117],
  ['F.DIST(1,2,2,FLAG)', 0.5, 0.25],
  ['T.DIST(0,1,FLAG)', 0.5, 0.3183098861837907],
  ['LOGNORM.DIST(1,0,1,FLAG)', 0.5, 0.3989422804014327],
  ['HYPGEOM.DIST(1,1,1,2,FLAG)', 1, 0.5],
  ['NEGBINOM.DIST(1,1,0.5,FLAG)', 0.75, 0.25],
  ['WEIBULL.DIST(1,1,1,FLAG)', 0.6321205588285577, 0.36787944117144233],
] as const)("selects CDF versus PDF/PMF with logical text: %s", (formula, cumulative, density) => {
  runAuditCase({formula: formula.replace('FLAG', '"TRUE"'), expected: approx(cumulative)});
  runAuditCase({formula: formula.replace('FLAG', '"FALSE"'), expected: approx(density)});
});

it.each([
  // rule-derived, unprobed: A20 is a blank cell, so const is FALSE.
  ['=LINEST({3;5},{1;2},A20)', matrix([[approx(2.6), 0]])],
  ['=LOGEST({4;8},{1;2},A20)', matrix([[approx(3.0314331330207964), 1]])],
  ['=TREND({3;5},{1;2},3,A20)', matrix([[approx(7.8)]])],
  ['=GROWTH({4;8},{1;2},0,A20)', matrix([[1]])],
  ['=LINEST({3;5},{1;2})', matrix([[2, 1]])],
  ['=LOGEST({4;8},{1;2})', matrix([[approx(2), approx(2)]])],
  ['=TREND({3;5},{1;2},3)', matrix([[7]])],
  ['=GROWTH({4;8},{1;2},0)', matrix([[approx(2)]])],
] as const)("distinguishes blank const from omitted const: %s", (formula, expected) => {
  runAuditCase({formula, cells: {"19,0": null}, expected});
});
