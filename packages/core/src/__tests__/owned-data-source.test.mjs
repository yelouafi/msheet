import {readFileSync} from "node:fs";
import {runInThisContext} from "node:vm";
import ts from "typescript";
import {expect, it} from "vitest";

it("does not use a global WeakSet ownership registry", () => {
  const source = readFileSync(new URL("../owned-data.ts", import.meta.url), "utf8");
  expect(source).not.toMatch(/\bWeakSet\b/);
});

function strictBrandHarness() {
  const source = readFileSync(new URL("../owned-data.ts", import.meta.url), "utf8");
  const entry = /static add\(copy: object\): void \{/g;
  expect(source.match(entry)).toHaveLength(1);
  // V8 allows private fields on sealed objects. Exercise the real implementation
  // with a stricter branding precondition, entirely in memory and test-local.
  const guarded = source.replace(entry, `$&
    if (!Object.isExtensible(copy)) throw new TypeError("Branding requires an extensible object.");
  `);
  const {outputText} = ts.transpileModule(guarded, {
    compilerOptions: {target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS},
  });
  return runInThisContext(`(exports => {${outputText}\nreturn exports;})`, {
    filename: "owned-data-strict-brand-harness.cjs",
  })({});
}

it("brands shallow records before freezing under strict branding", () => {
  const {ownData} = strictBrandHarness();
  const captured = ownData({value: 7});
  expect(captured).toEqual({value: 7});
  expect(Object.keys(captured)).toEqual(["value"]);
  expect(Object.isFrozen(captured)).toBe(true);
  expect(ownData(captured)).toBe(captured);
});

it("brands traversed records before freezing under strict branding", () => {
  const {ownData} = strictBrandHarness();
  const captured = ownData({child: {value: 7}});
  expect(captured).toEqual({child: {value: 7}});
  expect(Object.keys(captured)).toEqual(["child"]);
  expect(Object.keys(captured.child)).toEqual(["value"]);
  expect(Object.isFrozen(captured)).toBe(true);
  expect(Object.isFrozen(captured.child)).toBe(true);
  expect(ownData(captured)).toBe(captured);
  expect(ownData(captured.child)).toBe(captured.child);
});

it("brands traversed arrays before freezing under strict branding", () => {
  const {ownData} = strictBrandHarness();
  const captured = ownData([7]);
  expect(captured).toEqual([7]);
  expect(captured).toHaveLength(1);
  expect(Object.isFrozen(captured)).toBe(true);
  expect(ownData(captured)).toBe(captured);
});

it("brands builder finish before preventing extensions under strict branding", () => {
  const {createOwnedArrayBuilder, ownData} = strictBrandHarness();
  const builder = createOwnedArrayBuilder();
  builder.append(7);
  const captured = builder.finish();
  expect(captured).toEqual([7]);
  expect(captured).toHaveLength(1);
  expect(Object.isFrozen(captured)).toBe(true);
  expect(ownData(captured)).toBe(captured);
  expect(() => builder.append(8)).toThrow("closed");
  expect(() => builder.finish()).toThrow("closed");
});
