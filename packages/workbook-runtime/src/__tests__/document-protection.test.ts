import { expect, it, vi } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, normalizeWorksheetProtection } from "@msheet/core/protection";
import { decodeDocumentProtection } from "../features/document-protection";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const grid = {rows: 100, cols: 20};
const range = {start: {row: 0, col: 0}, end: {row: 99, col: 19}};
const policy = () => ({permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
const decode = (input: unknown) => decodeDocumentProtection(input, grid, budget());
const modern = {kind: "modern" as const, algorithm: "SHA-512", hashValue: "AQIDBA==", saltValue: "BAUGBw==", spinCount: 100000};

it("preserves normalized policy including password and open editable ranges through JSON", () => {
  const source = normalizeWorksheetProtection({...policy(), verifier: modern, editableRanges: [
    {name: "Input", ranges: [range], access: {kind: "open"}},
    {name: "Private", ranges: [range], access: {kind: "password", verifier: {kind: "legacy", hash: "ABCD"}}},
  ]}, grid);
  expect(decode(JSON.parse(JSON.stringify(source)))).toEqual(source);
});

it("preserves every explicit permission and owns nested access policy", () => {
  const input = {...policy(), verifier: {...modern}, editableRanges: [{name: "Input", ranges: [range], access: {kind: "open"}}]};
  for (const key of Object.keys(input.permissions) as (keyof typeof input.permissions)[]) input.permissions[key] = !input.permissions[key];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input.permissions.sort = false; input.verifier.spinCount = 0; input.editableRanges[0].ranges.push(range);
  expect(decoded.permissions.sort).toBe(true);
  expect(decoded.verifier).toMatchObject({spinCount: 100000});
  expect(decoded.editableRanges?.[0].ranges).toHaveLength(1);
  expect(Object.isFrozen(decoded.editableRanges?.[0].access)).toBe(true);
});

it.each([
  {kind: "legacy", hash: "ABC"}, {kind: "legacy", hash: "ZZZZ"}, {kind: "legacy", hash: "ABCD", spinCount: 1},
  {...modern, algorithm: " "}, {...modern, hashValue: "not-base64"}, {...modern, saltValue: ""},
  {...modern, spinCount: -1}, {...modern, spinCount: 0.5}, {...modern, spinCount: 4294967296},
].map(verifier => ({verifier})))("rejects invalid verifiers instead of discarding them: $verifier", ({verifier}) => {
  expect(() => decode({...policy(), verifier})).toThrow(TypeError);
  expect(() => decode({...policy(), editableRanges: [{name: "Input", ranges: [range], access: {kind: "password", verifier}}]})).toThrow(TypeError);
});

it("rejects missing permissions, unknown access modes, malformed ranges and conflicting names", () => {
  expect(() => decode({permissions: {sort: true}})).toThrow(TypeError);
  expect(() => decode({permissions: {...policy().permissions, sort: null}})).toThrow(TypeError);
  for (const access of [{kind: "unknown"}, {kind: "password"}, {kind: "open", verifier: modern}]) {
    expect(() => decode({...policy(), editableRanges: [{name: "Input", ranges: [range], access}]})).toThrow(TypeError);
  }
  for (const ranges of [[], [{start: {row: -1, col: 0}, end: range.end}], [{start: range.start, end: {row: 100, col: 0}}]]) {
    expect(() => decode({...policy(), editableRanges: [{name: "Input", ranges, access: {kind: "open"}}]})).toThrow(TypeError);
  }
  expect(() => decode({...policy(), editableRanges: ["Édit", "e\u0301DIT"].map(name => ({name, ranges: [range], access: {kind: "open"}}))})).toThrow("Duplicate");
});

it("rejects getter-backed policy and resource exhaustion without publishing a partial result", () => {
  const getter = vi.fn(() => "ABCD"), verifier = {kind: "legacy"};
  Object.defineProperty(verifier, "hash", {get: getter});
  expect(() => decode({...policy(), verifier})).toThrow(TypeError);
  const entries = [{name: "Input", ranges: [range], access: {kind: "open"}}];
  Object.defineProperty(entries, "0", {get: getter});
  expect(() => decode({...policy(), editableRanges: entries})).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentProtection({...policy(), editableRanges: [{name: "Input", ranges: new Array(1000), access: {kind: "open"}}]}, grid,
    budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
  expect(decodeDocumentProtection({...policy(), editableRanges: [{name: "Input", ranges: [range], access: {kind: "open"}}]}, grid,
    budget({maxMaterializedCells: 2})).editableRanges).toHaveLength(1);
});
