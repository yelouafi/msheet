import { expect, it, vi } from "vitest";
import { decodeDocumentPivotMeasures } from "../features/document-pivot-measures";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const measure = () => ({id: "sum", sourceFieldId: "amount", caption: " Sum ", summarizeBy: "sum"});
const decode = (input: unknown) => decodeDocumentPivotMeasures(input, budget());

it("preserves every value calculation kind and explicit versus omitted normal mode", () => {
  const calculations = [undefined, ...["normal", "percentOfGrandTotal", "percentOfRowTotal", "percentOfColumnTotal", "percentOfParentRowTotal", "percentOfParentColumnTotal"].map(kind => ({kind})),
    ...["runningTotal", "percentRunningTotal", "rankSmallestToLargest", "rankLargestToSmallest"].map(kind => ({kind, baseFieldId: "group"})),
    ...["differenceFrom", "percentDifferenceFrom"].flatMap(kind => ["previous", "next"].map(item => ({kind, baseFieldId: "group", baseItem: {kind: item}})))];
  for (const valueCalculation of calculations) {
    const input = [{...measure(), ...(valueCalculation === undefined ? {} : {valueCalculation}), displayFormat: ""}];
    expect(decode(JSON.parse(JSON.stringify(input)))).toEqual(input);
  }
  for (const summarizeBy of ["sum", "count", "countNumbers", "average", "min", "max"]) expect(decode([{...measure(), summarizeBy}])[0].summarizeBy).toBe(summarizeBy);
  expect(decode([])).toEqual([]);
});

it("owns explicit base-item values in the stored value domain", () => {
  for (const value of [null, "East", false, {kind: "number", value: 42}, {kind: "error", type: "#REF!", message: "saved"}]) {
    const input = [{...measure(), valueCalculation: {kind: "differenceFrom", baseFieldId: "group", baseItem: {kind: "item", value}}}];
    const decoded = decode(input);
    expect(decoded).toEqual(input);
    expect(Object.isFrozen(decoded[0].valueCalculation)).toBe(true);
    input[0].caption = "Changed";
    expect(decoded[0].caption).toBe(" Sum ");
  }
});

it.each([
  {id: ""}, {sourceFieldId: ""}, {caption: " "}, {summarizeBy: "median"}, {displayFormat: false},
  {valueCalculation: {kind: "normal", baseFieldId: "group"}},
  {valueCalculation: {kind: "runningTotal"}},
  {valueCalculation: {kind: "runningTotal", baseFieldId: "group", baseItem: {kind: "previous"}}},
  {valueCalculation: {kind: "differenceFrom", baseFieldId: "group"}},
  {valueCalculation: {kind: "differenceFrom", baseFieldId: "group", baseItem: {kind: "previous", value: 1}}},
  {valueCalculation: {kind: "differenceFrom", baseFieldId: "group", baseItem: {kind: "item", value: 1}}},
].map(patch => ({patch})))("rejects invalid saved measures: $patch", ({patch}) => {
  expect(() => decode([{...measure(), ...patch}])).toThrow(TypeError);
});

it("rejects duplicate IDs/captions, nested getters, sparse lists and allocation exhaustion", () => {
  expect(() => decode([measure(), {...measure(), caption: "Other"}])).toThrow(TypeError);
  expect(() => decode([measure(), {...measure(), id: "other", caption: "SUM"}])).toThrow(TypeError);
  expect(() => decode(new Array(1))).toThrow(TypeError);
  const getter = vi.fn(() => "previous"), baseItem = {}; Object.defineProperty(baseItem, "kind", {get: getter});
  expect(() => decode([{...measure(), valueCalculation: {kind: "differenceFrom", baseFieldId: "group", baseItem}}])).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotMeasures([measure(), {...measure(), id: "other", caption: "Other"}], budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});
