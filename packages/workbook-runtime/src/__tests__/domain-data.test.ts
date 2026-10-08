import { expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { restoreDomainData, storeDomainData } from "../model/domain-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

it("encodes nested domain errors and detaches each restored invocation", () => {
  const error = new SpreadsheetError(ErrorType.REF, "Missing sheet");
  const input = {filters: [{items: [error]}], value: {kind: "number" as const, value: 2}};
  const stored = storeDomainData(input);
  error.message = "Changed";
  input.value.value = 9;
  expect(stored.filters[0].items[0]).toEqual({kind: "error", type: ErrorType.REF, message: "Missing sheet"});
  expect(stored.value.value).toBe(2);
  expect(Object.isFrozen(stored.filters[0].items[0])).toBe(true);
  const restored = restoreDomainData<typeof input>(stored);
  expect(restored.filters[0].items[0]).toBeInstanceOf(SpreadsheetError);
  restored.filters[0].items[0].message = "Private change";
  restored.value.value = 5;
  const second = restoreDomainData<typeof input>(stored);
  expect(second.filters[0].items[0].message).toBe("Missing sheet");
  expect(second.value.value).toBe(2);
});

it("reserves sparse array lengths before examining children", () => {
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 10}));
  let calls = 0;
  const sparse = new Array(0xffffffff);
  Object.defineProperty(sparse, "0", {get() { calls++; throw new Error("Must not run"); }});
  expect(() => storeDomainData(sparse, budget)).toThrow("maxMaterializedCells");
  expect(calls).toBe(0);
});

it("counts record properties, array slots and extra array properties", () => {
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 7}));
  const items = Object.assign([1, , {value: 2}], {label: "items"});
  const stored = storeDomainData({items, empty: []}, budget);
  expect(budget.remaining("maxMaterializedCells")).toBe(0);
  expect(stored.items.length).toBe(3);
  expect(1 in stored.items).toBe(false);
  expect(stored.items.label).toBe("items");
  expect(Object.isFrozen(stored.items[2])).toBe(true);
});

it("charges shared data once but counts every reference traversal", () => {
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 3, maxExpressionSteps: 4}));
  const shared = {value: 2};
  const stored = storeDomainData([shared, shared], budget);
  expect(stored[0]).toBe(stored[1]);
  expect(stored[0]).not.toBe(shared);
  expect(budget.remaining("maxMaterializedCells")).toBe(0);
  expect(budget.remaining("maxExpressionSteps")).toBe(0);
});

it("bounds traversal even when nested containers have no leaf values", () => {
  const budget = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 2}));
  expect(() => storeDomainData([[[]]], budget)).toThrow("maxExpressionSteps");
});

it("reserves encoded spreadsheet errors before reading their fields", () => {
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2}));
  let calls = 0;
  const error = new SpreadsheetError(ErrorType.REF);
  Object.defineProperty(error, "message", {get() {calls++; return "hidden";}});
  expect(() => storeDomainData(error, budget)).toThrow("maxMaterializedCells");
  expect(calls).toBe(0);
});

it("preserves special keys and rejects hidden authority without running accessors", () => {
  const input = Object.fromEntries([["__proto__", new SpreadsheetError(ErrorType.NA)]]);
  const restored = restoreDomainData<typeof input>(storeDomainData(input));
  expect(Object.hasOwn(restored, "__proto__")).toBe(true);
  expect(restored.__proto__).toBeInstanceOf(SpreadsheetError);
  let calls = 0;
  const accessor = Object.defineProperty({}, "value", {get() {calls++; return 1;}});
  expect(() => storeDomainData(accessor)).toThrow("accessors");
  expect(calls).toBe(0);
  expect(() => storeDomainData({callback: () => 1})).toThrow("data only");
  expect(() => storeDomainData(new Map())).toThrow("plain records");
  const cycle: {self?: unknown} = {}; cycle.self = cycle;
  expect(() => storeDomainData(cycle)).toThrow("acyclic");
});
