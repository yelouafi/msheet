import { expect, it, vi } from "vitest";
import type { ConditionalFormatCondition } from "@msheet/core/types";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentConditionalFormats } from "../features/document-conditional-formats";
import { decodeDocumentConditionalFormatCondition as condition } from "../model/document-conditional-format-condition";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const grid = {rows: 100, cols: 20}, range = {start: {row: 1, col: 0}, end: {row: 5, col: 0}};
const rule = () => ({id: "cf", priority: 4, ranges: [range], condition: {type: "blank", operator: "blank"}, format: {bold: false}});
const decode = (input: unknown) => decodeDocumentConditionalFormats(input, grid, budget());
const conditions: ConditionalFormatCondition[] = [
  {type: "cellValue", operator: "between", value: 2, value2: 10},
  {type: "text", operator: "contains", value: " A "}, {type: "blank", operator: "nonBlank"}, {type: "error", operator: "nonError"},
  {type: "duplicateValues", operator: "unique"}, {type: "averageValues", operator: "atOrAboveAverage"},
  {type: "date", operator: "last7Days"}, {type: "date", operator: "dateBefore", value: {kind: "formula", formula: "=A1"}},
  {type: "formula", formula: "=A1>0"}, {type: "rankedValues", direction: "bottom", mode: "percent", value: 12.5},
  {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00", min: {type: "percentile", value: 10}, max: {type: "max"}},
  {type: "dataBar", color: "#112233", min: {type: "formula", value: {kind: "formula", formula: "=A1"}}, showValue: false},
  {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33, inclusive: false}, {type: "percent", value: 67}]},
];

it("decodes exported rules across all condition families with exact priority and anchor metadata", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  for (const condition of conditions) {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [range], condition, format: {bold: true}, formulaAnchor: {row: 0, col: 0}, stopIfTrue: false,
    }})).status).toBe("committed");
  }
  const saved = runtime.snapshot().document().sheets["sheet-1"].conditionalFormats;
  expect(decode(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
});

it("preserves persisted operands, explicit flags and formula errors without authoring normalization", () => {
  for (const input of conditions) expect(condition(input)).toEqual(input);
  const reversed = {type: "cellValue", operator: "between", value: 10, value2: 2};
  expect(condition(reversed)).toEqual(reversed);
  expect(condition({type: "formula", formula: "=#REF!"})).toEqual({type: "formula", formula: "=#REF!"});
  expect(condition({type: "iconSet", iconSet: "3Arrows", reverse: false, showValue: true,
    thresholds: [{type: "number", value: 1, inclusive: true}, {type: "formula", value: {kind: "formula", formula: "=A1"}}]}))
    .toMatchObject({reverse: false, showValue: true, thresholds: [{inclusive: true}, {type: "formula"}]});
});

it("keeps scope-only Pivot rules, tied priority order and absent formula anchors", () => {
  const input = [rule(), {...rule(), id: "pivot", ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "p", measureId: "m"}}];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  expect(decoded[0]).not.toHaveProperty("formulaAnchor");
  input[0].format.bold = true;
  expect(decoded[0].format.bold).toBe(false);
  expect(Object.isFrozen(decoded[1].scope)).toBe(true);
});

it.each([
  {type: "blank", operator: "blank", value: 1}, {type: "text", operator: "contains", value: false},
  {type: "cellValue", operator: "equalTo", value: 1, value2: 2}, {type: "cellValue", operator: "between", value: 1},
  {type: "formula", formula: "A1"}, {type: "date", operator: "today", value: 1},
  {type: "rankedValues", direction: "top", mode: "count", value: 1.5},
  {type: "colorScale", minColor: "#fff", maxColor: "#000", min: {type: "percent", value: 101}},
  {type: "dataBar", color: "#fff", min: {type: "mid"}}, {type: "dataBar", color: "invalid"},
  {type: "iconSet", iconSet: "3Arrows", thresholds: new Array(2)},
  {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "min"}, {type: "max"}]},
].map(input => ({input})))("rejects malformed persisted conditions: $input", ({input}) => {
  expect(() => condition(input)).toThrow(TypeError);
});

it("rejects malformed owners, derived format values and nested getters", () => {
  for (const patch of [{priority: -1}, {ranges: []}, {formulaAnchor: {row: 1048576, col: 0}}, {stopIfTrue: null},
    {format: {dataBar: {ratio: 1}}}, {scope: {kind: "pivotTableValues", pivotTableId: "p", measureId: ""}}]) {
    expect(() => decode([{...rule(), ...patch}])).toThrow(TypeError);
  }
  expect(() => decode([rule(), rule()])).toThrow("identity");
  const getter = vi.fn(() => "#fff"), input = {type: "dataBar"};
  Object.defineProperty(input, "color", {get: getter});
  expect(() => condition(input)).toThrow(TypeError);
  const thresholds = [{type: "number", value: 1}, {type: "number", value: 2}];
  Object.defineProperty(thresholds, "0", {get: getter});
  expect(() => condition({type: "iconSet", iconSet: "3Arrows", thresholds})).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
});

it("charges coverage metadata before allocation without traversing covered cells", () => {
  const input = [{...rule(), ranges: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 16383}}]}];
  expect(decodeDocumentConditionalFormats(input, grid, budget({maxMaterializedCells: 2}))).toEqual(input);
  expect(() => decode([{...rule(), ranges: [{start: {row: 0, col: 0}, end: {row: 1048576, col: 16383}}]}])).toThrow("coordinate");
  expect(() => decodeDocumentConditionalFormats([{...rule(), ranges: new Array(1000)}], grid, budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
});
