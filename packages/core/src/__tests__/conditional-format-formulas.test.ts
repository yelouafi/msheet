import {expect, it} from "vitest";
import type {ConditionalFormatCondition} from "../types";
import {rewriteConditionalFormatConditionFormulas} from "../conditional-format-formulas";

it("rewrites every original formula-bearing conditional-format variant", () => {
  const conditions: ConditionalFormatCondition[] = [
    {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=A1"}, value2: {kind: "formula", formula: "=B1"}},
    {type: "text", operator: "contains", value: {kind: "formula", formula: "=C1"}},
    {type: "colorScale", minColor: "#000000", min: {type: "formula", value: {kind: "formula", formula: "=D1"}},
      maxColor: "#ffffff", max: {type: "formula", value: {kind: "formula", formula: "=E1"}}},
    {type: "dataBar", color: "#336699", min: {type: "formula", value: {kind: "formula", formula: "=F1"}},
      max: {type: "formula", value: {kind: "formula", formula: "=G1"}}},
    {type: "iconSet", iconSet: "3Arrows", thresholds: [
      {type: "percent", value: {kind: "formula", formula: "=H1"}}, {type: "formula", value: {kind: "formula", formula: "=I1"}},
    ]},
    {type: "formula", formula: "=J1>0"},
    {type: "date", operator: "dateAfter", value: {kind: "formula", formula: "=K1"}},
  ];
  const before = JSON.stringify(conditions);
  const rewritten = conditions.map(condition => rewriteConditionalFormatConditionFormulas(condition, formula => formula.replace(/1/g, "2")));
  expect(JSON.stringify(rewritten)).not.toContain("1");
  expect(JSON.stringify(rewritten)).toContain("=K2");
  for (const column of "ABCDEFGHIJK") expect(JSON.stringify(rewritten)).toContain(`=${column}2`);
  expect(JSON.stringify(conditions)).toBe(before);
});
