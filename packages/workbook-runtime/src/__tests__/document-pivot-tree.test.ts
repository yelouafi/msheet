import { computePivotOutput } from "@msheet/pivot";
import { expect, it, vi } from "vitest";
import { decodeDocumentPivotTree } from "../features/document-pivot-tree";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const node = (id = "a", fieldId = "region", count = 1) => ({id, fieldId, memberKey: `key-${id}`, value: id, displayValue: id, recordCount: count, children: []});
const decode = (input: unknown) => decodeDocumentPivotTree(input, ["region", "city"], 3, budget());

it("retains hierarchy order, typed values, empty members and owned children", () => {
  const input = [{...node("north", "region", 2), children: [node("one", "city"), node("two", "city")]}, node("empty", "region", 0)];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input[0].children[0].value = "Changed";
  expect(decoded[0].children[0].value).toBe("one"); expect(Object.isFrozen(decoded[0].children)).toBe(true);
  expect(decode([{...node(), value: {kind: "number", value: 1}, displayValue: "1"}])[0].displayValue).toBe("1");
});

it("rejects wrong axes, duplicate identities, excessive child counts and malformed values", () => {
  for (const input of [[node("a", "wrong")], [node(), node()], [{...node(), children: [node("a", "city")]}],
    [{...node(), children: [node("x", "city", 2)]}], [node("a", "region", 4)], [{...node(), value: 1}], new Array(1)]) {
    expect(() => decode(input)).toThrow(TypeError);
  }
  expect(() => decodeDocumentPivotTree([node()], [], 3, budget())).toThrow(TypeError);
});

it("rejects nested getters and cycles without invoking or recursively traversing them", () => {
  const getter = vi.fn(() => []), input = node(); Object.defineProperty(input, "children", {get: getter});
  expect(() => decode([input])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  const cyclic: {children: unknown[]} & ReturnType<typeof node> = node(); cyclic.children.push(cyclic as never);
  expect(() => decode([cyclic])).toThrow(TypeError);
});

it("handles deep schemas iteratively while enforcing allocation and edge limits", () => {
  const fields = Array.from({length: 2000}, (_, index) => `f${index}`);
  let tree: unknown[] = [];
  for (let index = fields.length - 1; index >= 0; index--) tree = [{...node(`n${index}`, fields[index]), children: tree}];
  const decoded = decodeDocumentPivotTree(tree, fields, 1, budget());
  let depth = 0, cursor = decoded;
  while (cursor.length) {depth++; cursor = cursor[0].children;}
  expect(depth).toBe(2000);
  expect(() => decodeDocumentPivotTree(tree, fields, 1, budget({maxDependencyEdges: 10}))).toThrow("maxDependencyEdges");
  expect(() => decodeDocumentPivotTree([node(), node("b")], fields, 3, budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});

it("round-trips a computed two-level Pivot hierarchy", () => {
  const output = computePivotOutput({fields: [{id: "region", name: "Region"}, {id: "city", name: "City"}],
    records: [{region: "North", city: "A"}, {region: "North", city: "B"}, {region: "South", city: "C"}],
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "city", caption: "Count", summarizeBy: "count"}]}});
  expect(decode(JSON.parse(JSON.stringify(output.result.rowTree)))).toEqual(output.result.rowTree);
});
