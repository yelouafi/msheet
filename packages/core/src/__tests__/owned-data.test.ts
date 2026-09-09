import { expect, it } from "vitest";
import { ownData } from "../owned-data";

it("owns nested aliases and reuses only graphs sealed by this boundary", () => {
  const nested = {value: 1}, source = Object.freeze({first: nested, second: nested});
  const captured = ownData(source);
  nested.value = 2;
  expect(captured.first.value).toBe(1);
  expect(captured.first).toBe(captured.second);
  expect(Object.isFrozen(captured.first)).toBe(true);
  expect(ownData(captured)).toBe(captured);
});

it("rejects accessors without evaluating them and rejects mutable instances and cycles", () => {
  let called = false;
  expect(() => ownData({get value() {called = true; return 1;}})).toThrow("accessors");
  expect(called).toBe(false);
  expect(() => ownData(new Map())).toThrow("plain records");
  const cyclic: {self?: unknown} = {}; cyclic.self = cyclic;
  expect(() => ownData(cyclic)).toThrow("acyclic");
});

it("seals null-prototype records with special and non-enumerable data keys", () => {
  const source = Object.create(null);
  Object.defineProperty(source, "__proto__", {value: {owned: true}});
  Object.defineProperty(source, "constructor", {value: "plain data"});
  const captured = ownData(source);
  expect(Object.getPrototypeOf(captured)).toBeNull();
  expect(captured.__proto__.owned).toBe(true);
  expect(captured.constructor).toBe("plain data");
  for (const key of ["__proto__", "constructor"]) expect(Object.getOwnPropertyDescriptor(captured, key)).toMatchObject({
    enumerable: true, configurable: false, writable: false,
  });
});

it("preserves sparse array length and owns custom array keys without changing its prototype", () => {
  const source = new Array(5);
  source[2] = {value: 3};
  Object.defineProperty(source, "__proto__", {value: {value: 4}, enumerable: true});
  const captured = ownData(source);
  source[2].value = 99;
  expect(Array.isArray(captured)).toBe(true);
  expect(Object.getPrototypeOf(captured)).toBe(Array.prototype);
  expect(captured.length).toBe(5);
  expect(Object.prototype.hasOwnProperty.call(captured, 0)).toBe(false);
  expect(captured[2].value).toBe(3);
  expect(Object.getOwnPropertyDescriptor(captured, "__proto__")?.value).toEqual({value: 4});
  expect(Object.isFrozen(captured)).toBe(true);
});

it("keeps scalar rejection and aliases on the allocation-free root path", () => {
  expect(ownData(undefined)).toBeUndefined(); expect(ownData(3)).toBe(3);
  expect(() => ownData(Symbol("value"))).toThrow("data only");
  expect(() => ownData(() => 1)).toThrow("data only");
  const captured = ownData({value: 1});
  expect(ownData(captured)).toBe(captured);
});
