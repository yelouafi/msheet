import { expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { restoreDomainData, storeDomainData } from "../model/domain-data";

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
