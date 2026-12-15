import {expect, it} from "vitest";
import {PackedGraphCodec} from "../internal/packed-graph";
import {ownData} from "../internal/owned-data";

it("matches cold full capture exactly across schema, alias, hole, fixed-value and numeric transitions", () => {
  const codec = new PackedGraphCodec<unknown>(), shared = ownData({n: 1}), holes = new Array(4); holes[1] = undefined;
  const values = [
    {kind: "literal", a: 1, b: {kind: "text", value: "old"}},
    {kind: "literal", a: -0, b: {kind: "text", value: "new"}},
    {kind: "literal", a: 99, b: {kind: "number", value: NaN}},
    {kind: "literal", a: Infinity, b: {kind: "text", value: "last"}},
    {a: shared, b: shared}, {a: {n: 2}, b: {n: 2}}, {a: shared, b: shared},
    {a: 1, b: 2}, {b: 3, a: 4}, {a: 5, b: 6},
    {items: holes, explicit: undefined}, {items: [undefined, 1, , undefined], explicit: undefined},
    {items: holes}, {items: holes, explicit: undefined},
    {kind: "compiled", functionId: "first", name: "First", span: {start: 0, end: 5}, literal: "01.00"},
    {kind: "compiled", functionId: "second", name: "Second", span: {start: 3, end: 11}, literal: "1e2"},
  ].map(ownData);
  expect(values).toHaveLength(16);
  for (const value of values) {
    const fast = codec.capture(value), full = new PackedGraphCodec<unknown>().capture(value);
    expect(fast.template).toEqual(full.template); expect(fast.numbers).toEqual(full.numbers); expect(fast.texts).toEqual(full.texts);
    const read = codec.read(codec.packCaptured([fast]), 0, false); expect(read).toEqual(value);
    expect(Object.keys(read as object)).toEqual(Object.keys(value));
  }
});

it("refreshes weak observed bridges on matched templates and discards recent candidates on close", () => {
  const codec = new PackedGraphCodec<{a: {n: number}; b: {n: number}}>(), shared = ownData({n: 1});
  const original = ownData({a: shared, b: shared}), cold = codec.capture(original);
  expect(cold.bridges).toBeUndefined(); codec.observe(original);
  const matched = codec.capture(original); expect(matched.template).toBe(cold.template);
  expect(codec.read(codec.packCaptured([matched]), 0)).toBe(original);
  codec.close(); const fresh = codec.capture(original); expect(fresh.template).not.toBe(cold.template);
  expect(codec.read(codec.packCaptured([fresh]), 0)).toBe(original);
});

it("evicts the oldest structure when a 129th distinct template enters the bounded pool", () => {
  const codec = new PackedGraphCodec<unknown>(), firstValue = ownData({kind: "shape-0", value: 0}), first = codec.capture(firstValue);
  for (let index = 1; index < 128; index++) codec.capture(ownData({kind: `shape-${index}`, value: index}));
  expect(codec.capture(firstValue).template).toBe(first.template);
  codec.capture(ownData({kind: "shape-128", value: 128}));
  const evicted = codec.capture(firstValue); expect(evicted.template).toEqual(first.template); expect(evicted.template).not.toBe(first.template);
});

it("bounds weak semantic interning while preserving recent held record identities", () => {
  const codec = new PackedGraphCodec<{value: number}>(), pack = codec.pack(Array.from({length: 129}, (_, value) => ownData({value})));
  const held = Array.from({length: 129}, (_, slot) => codec.read(pack, slot));
  expect(held).toHaveLength(129);
  const oldest = codec.read(codec.pack([ownData({value: 0})]), 0), recent = codec.read(codec.pack([ownData({value: 128})]), 0);
  expect(oldest).toEqual(held[0]); expect(oldest).not.toBe(held[0]); expect(recent).toBe(held[128]);
});
