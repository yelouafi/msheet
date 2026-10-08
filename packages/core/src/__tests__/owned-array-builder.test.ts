import {expect, it, vi} from "vitest";
import {createOwnedArrayBuilder, ownData} from "../owned-data";

it("captures each entry at append time and publishes only a frozen owned array", () => {
  const builder = createOwnedArrayBuilder<{nested: {value: number}}>();
  const source = {nested: {value: 1}};
  builder.append(source); source.nested.value = 2; builder.append(source);
  const result = builder.finish(); source.nested.value = 3;
  expect(result).toEqual([{nested: {value: 1}}, {nested: {value: 2}}]);
  expect(Object.isFrozen(result)).toBe(true); expect(Object.isFrozen(result[0].nested)).toBe(true);
  expect(Object.getPrototypeOf(result)).toBe(Array.prototype);
  expect(Object.getOwnPropertyDescriptor(result, "0")).toMatchObject({writable: false, configurable: false});
  expect(Object.getOwnPropertyDescriptor(result, "length")).toMatchObject({writable: false, configurable: false});
  expect(Reflect.set(result, "0", source)).toBe(false);
  expect(Reflect.set(result, "2", source)).toBe(false);
  expect(Reflect.set(result, "length", 0)).toBe(false);
  expect(Reflect.deleteProperty(result, "0")).toBe(false);
  expect(ownData(result)).toBe(result);
  expect(() => builder.append(source)).toThrow("closed");
  expect(() => builder.finish()).toThrow("closed");
});
it("rejects unsafe entries without invoking getters or poisoning previously captured entries", () => {
  const builder = createOwnedArrayBuilder<unknown>(), getter = vi.fn(() => 9);
  builder.append(undefined); builder.append(null);
  expect(() => builder.append({get value() {return getter();}})).toThrow("accessors");
  const cyclic: {self?: unknown} = {}; cyclic.self = cyclic;
  expect(() => builder.append(cyclic)).toThrow("acyclic");
  expect(getter).not.toHaveBeenCalled();
  const owned = ownData({value: 1}); builder.append(owned); builder.append(owned);
  const result = builder.finish();
  expect(result).toEqual([undefined, null, {value: 1}, {value: 1}]); expect(result[2]).toBe(result[3]);
});
it("does not invoke inherited index setters while constructing the private draft", () => {
  const builder = createOwnedArrayBuilder<number>();
  let calls = 0;
  Object.defineProperty(Array.prototype, "0", {set() {calls++;}, configurable: true});
  let result: readonly number[];
  try {builder.append(7); result = builder.finish();}
  finally {delete (Array.prototype as unknown as Record<string, unknown>)["0"];}
  expect(calls).toBe(0); expect(result!).toEqual([7]);
});
