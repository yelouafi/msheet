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
