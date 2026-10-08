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

it("captures flat records sharing owned children and falls back for fresh nested data", () => {
  const data = ownData({value: 1});
  const source = {row: 1, col: 2, data}, captured = ownData(source);
  source.row = 9;
  expect(captured).not.toBe(source); expect(captured.row).toBe(1);
  expect(captured.data).toBe(data); expect(Object.isFrozen(captured)).toBe(true);
  const fresh = {value: 2};
  const mixed = ownData({data, first: fresh, second: fresh});
  fresh.value = 10;
  expect(mixed.data).toBe(data);
  expect(mixed.first).toBe(mixed.second); expect(mixed.first.value).toBe(2);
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
  for (const key of ["2", "__proto__"]) expect(Object.getOwnPropertyDescriptor(captured, key)).toMatchObject({
    enumerable: true, configurable: false, writable: false,
  });
  expect(Object.getOwnPropertyDescriptor(captured, "length")).toMatchObject({value: 5, writable: false});
  expect(Reflect.set(captured, "2", {value: 99})).toBe(false);
  expect(Reflect.deleteProperty(captured, "2")).toBe(false);
  expect(Reflect.set(captured, "length", 0)).toBe(false);
});

it("keeps scalar rejection and aliases on the allocation-free root path", () => {
  expect(ownData(undefined)).toBeUndefined(); expect(ownData(3)).toBe(3);
  expect(() => ownData(Symbol("value"))).toThrow("data only");
  expect(() => ownData(() => 1)).toThrow("data only");
  const captured = ownData({value: 1});
  expect(ownData(captured)).toBe(captured);
});

it("distinguishes completed aliases from references to an active ancestor", () => {
  const leaf = {value: 1}, branch = {leaf, aliases: [leaf, leaf]};
  const source = {branch, aliases: [branch, leaf], leaf};
  const captured = ownData(source);
  expect(captured.aliases[0]).toBe(captured.branch);
  expect(captured.aliases[1]).toBe(captured.leaf);
  expect(captured.branch.leaf).toBe(captured.leaf);
  expect(captured.branch.aliases[0]).toBe(captured.branch.aliases[1]);
  expect(captured.leaf).not.toBe(leaf);
  leaf.value = 8;
  expect(captured.leaf.value).toBe(1);

  const ancestor: {leaf: typeof leaf; children: unknown[]} = {leaf, children: []};
  const self: {next?: unknown} = {}; self.next = self;
  expect(() => ownData({self})).toThrow("acyclic");
  ancestor.children.push({back: ancestor});
  expect(() => ownData(ancestor)).toThrow("acyclic");
  expect(Object.isFrozen(ancestor)).toBe(false);
  expect(Object.isFrozen(ancestor.children)).toBe(false);
  ancestor.children.length = 0;
  const recovered = ownData(ancestor);
  expect(recovered.leaf.value).toBe(8);
  expect(recovered.children).toEqual([]);
  expect(Object.isFrozen(recovered.children)).toBe(true);
});

it("does not invoke nested accessors or treat a failed capture as owned", () => {
  const shared = {value: 1}, nested = Object.create(null);
  let calls = 0;
  Object.defineProperty(nested, "hidden", {get() {calls++; return shared;}, configurable: true});
  const source = {first: shared, nested, again: shared};
  expect(() => ownData(source)).toThrow("accessors");
  expect(calls).toBe(0);
  expect(Object.isFrozen(shared)).toBe(false);
  delete nested.hidden;
  nested.data = shared;
  shared.value = 2;
  const captured = ownData(source);
  expect(captured.first.value).toBe(2);
  expect(captured.first).toBe(captured.again);
  expect(captured.nested.data).toBe(captured.first);
});

it("preserves the alias topology of seeded acyclic graphs without retaining source nodes", () => {
  let seed = 0x81ac37;
  const next = (max: number) => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % max;};
  type Node = {value: number; links: Node[]};
  for (let sample = 0; sample < 40; sample++) {
    const nodes: Node[] = [], indices: number[][] = [];
    for (let index = 0; index < 16; index++) {
      const links = index ? [next(index), next(index), next(index)] : [];
      indices.push(links); nodes.push({value: index, links: links.map(prior => nodes[prior])});
    }
    const captured = ownData(nodes);
    for (let index = 0; index < nodes.length; index++) {
      expect(captured[index]).not.toBe(nodes[index]);
      expect(captured[index].value).toBe(index);
      expect(Object.isFrozen(captured[index])).toBe(true);
      expect(Object.isFrozen(captured[index].links)).toBe(true);
      for (let link = 0; link < indices[index].length; link++) expect(captured[index].links[link]).toBe(captured[indices[index][link]]);
      nodes[index].value = -1;
      expect(captured[index].value).toBe(index);
    }
  }
});
