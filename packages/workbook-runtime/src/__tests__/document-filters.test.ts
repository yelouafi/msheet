import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentFilters } from "../features/document-filters";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const grid = {rows: 20, cols: 10};
const filter = () => ({range: {start: {row: 0, col: 0}, end: {row: 10, col: 5}}, hasHeaders: true, hasTotals: false, criteria: {}});
const decode = (input: unknown) => decodeDocumentFilters(input, grid, budget());

it("decodes actual exported independent filter regions without losing identities or flags", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  for (const [filterId, col] of [["first", 0], ["second", 3]] as const) {
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1", filterId},
      range: {start: {row: 0, col}, end: {row: 10, col: col + 1}}, hasHeaders: true, hasTotals: true,
      criteria: {[col]: {type: "oneOf", values: ["", false, 0, "A"], includeBlank: false}}})).status).toBe("committed");
  }
  const saved = runtime.snapshot().document().sheets["sheet-1"].filters;
  expect(decode(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
});

it("preserves all criterion families, value types, empty lists and sort semantics", () => {
  const criteria = {0: {type: "blank"}, 1: {type: "oneOf", values: [], includeBlank: true},
    2: {type: "compound", operator: "or", criteria: [{type: "dateOnOrAfter", value: 45000}, {type: "lessThan", value: 0}]},
    3: {type: "color", target: "bgColor"}, 4: {type: "notContains", value: false}, 5: {type: "equals", value: ""}};
  const input = {region: {...filter(), criteria, sort: {kind: "color", col: 2, target: "textColor", color: "#ABC"}}};
  const decoded = decode(input);
  expect(decoded.region.criteria).toEqual(criteria);
  expect(decoded.region.sort).toEqual({kind: "color", col: 2, target: "textColor", color: "#aabbcc"});
  criteria[2].criteria[0].value = 0;
  expect(decoded.region.criteria[2]).toMatchObject({criteria: [{value: 45000}, {value: 0}]});
  expect(Object.isFrozen(decoded.region.criteria[2])).toBe(true);
  expect(decode({r: {...filter(), sort: {kind: "value", col: 5, order: "desc"}}}).r.sort).toEqual({kind: "value", col: 5, order: "desc"});
});

it.each([
  {range: {start: {row: 10, col: 0}, end: {row: 0, col: 5}}},
  {range: {start: {row: 0, col: 0}, end: {row: 20, col: 5}}},
  {range: {start: {row: 0, col: 0}, end: {row: 10, col: 5}, sheet: "other"}},
  {hasHeaders: null}, {hasTotals: undefined},
  {criteria: {"01": {type: "blank"}}}, {criteria: {6: {type: "blank"}}},
  {criteria: {0: {type: "blank", value: "discarded"}}},
  {criteria: {0: {type: "equals", value: Infinity}}},
  {criteria: {0: {type: "oneOf", values: new Array(2)}}},
  {criteria: {0: {type: "compound", operator: "and", criteria: [{type: "oneOf", values: []}, {type: "blank"}]}}},
  {criteria: {0: {type: "color", target: "bgColor", color: {}}}},
  {sort: {kind: "value", col: 6, order: "asc"}}, {sort: {kind: "value", col: 0, order: "up"}},
  {sort: {kind: "value", col: 0, order: "asc", color: "#fff"}},
  {sort: {kind: "color", col: 0, target: "borderColor"}},
].map(patch => ({patch})))("rejects malformed saved filter definitions: $patch", ({patch}) => {
  expect(() => decode({r: {...filter(), ...patch}})).toThrow(TypeError);
});

it("rejects accessors without invoking them at every nested collection boundary", () => {
  const getter = vi.fn(() => "blank"), badCriterion = {};
  Object.defineProperty(badCriterion, "type", {get: getter});
  expect(() => decode({r: {...filter(), criteria: {0: badCriterion}}})).toThrow(TypeError);
  const values = ["A"];
  Object.defineProperty(values, "0", {get: getter});
  expect(() => decode({r: {...filter(), criteria: {0: {type: "oneOf", values}}}})).toThrow(TypeError);
  const map = {};
  Object.defineProperty(map, "r", {get: getter});
  expect(() => decode(map)).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
});

it("charges large value lists before materialization and publishes no partial decoder result", () => {
  expect(() => decodeDocumentFilters({r: {...filter(), criteria: {0: {type: "oneOf", values: new Array(1000)}}}}, grid,
    budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
  expect(() => decode({valid: filter(), invalid: {...filter(), hasHeaders: "yes"}})).toThrow(TypeError);
  expect(decode({valid: filter()})).toEqual({valid: {...filter(), hiddenRows: {}}});
  expect(() => decode({"": filter()})).toThrow(TypeError);
});
