import {expect, it, vi} from "vitest";
import {createOwnedNumericBackend, numberBackend, type NumericBackend} from "../numeric";

it("captures distinct frozen adapters before caller method replacement", () => {
  const supplied: NumericBackend = {...numberBackend}, first = createOwnedNumericBackend(supplied);
  expect(first).not.toBe(supplied); expect(Object.getPrototypeOf(first)).toBeNull(); expect(Object.isFrozen(first)).toBe(true);
  expect(first.fromNumber(2)).toEqual({kind: "number", value: 2});
  Reflect.set(supplied, "fromNumber", (value: number) => ({kind: "number", value: value + 100}));
  const second = createOwnedNumericBackend(supplied);
  expect(first.fromNumber(2)).toEqual({kind: "number", value: 2});
  expect(second.fromNumber(2)).toEqual({kind: "number", value: 102}); expect(second).not.toBe(first);
  const one = createOwnedNumericBackend(numberBackend), two = createOwnedNumericBackend(numberBackend);
  expect(Object.isFrozen(numberBackend)).toBe(true); expect(one).not.toBe(numberBackend); expect(two).not.toBe(one);
  expect(() => {(one as {id: string}).id = "hostile";}).toThrow();
});

it.each(["parseInput", "parseFormulaLiteral", "parseText"] as const)("owns retained %s results and preserves null", method => {
  const retained = {kind: "number" as const, value: 9}, implementation = vi.fn((text: string) => text === "empty" ? null : retained);
  const captured = createOwnedNumericBackend({...numberBackend, [method]: implementation});
  const first = captured[method]("9"); retained.value = 99;
  expect(first).toEqual({kind: "number", value: 9}); expect(first).not.toBe(retained);
  expect(captured[method]("empty")).toBeNull(); expect(implementation).toHaveBeenCalledWith("empty");
});

it("detaches numeric arguments and results across host arithmetic and conversion", () => {
  const left = {kind: "number" as const, value: 1}, right = {kind: "number" as const, value: 2}, returned = {kind: "number" as const, value: 3};
  const binary = vi.fn((a, b) => {a.value = 90; b.value = 91; return returned;});
  const unary = vi.fn(value => {value.value = 92; return returned;});
  const captured = createOwnedNumericBackend({...numberBackend, add: binary, abs: unary,
    round: (value, places) => {expect(places).toBe(2); return unary(value);},
    toApproxNumber: value => {value.value = 99; return 4;},
    toCanonicalString: value => {value.value = 99; return "4";},
    compare: (a, b) => {a.value = 98; b.value = 97; return -1;},
  });
  const outputs = [captured.add(left, right), captured.abs(left), captured.round(left, 2)];
  expect(captured.toApproxNumber(left)).toBe(4); expect(captured.toCanonicalString(left)).toBe("4");
  expect(captured.compare(left, right)).toBe(-1);
  returned.value = 300;
  expect(outputs).toEqual(Array.from({length: 3}, () => ({kind: "number", value: 3})));
  expect(left.value).toBe(1); expect(right.value).toBe(2);
  expect(binary.mock.calls[0][0]).not.toBe(left); expect(binary.mock.calls[0][1]).not.toBe(right);
});

it.each([
  {method: "fromNumber", value: {kind: "number", value: NaN}, call: (backend: NumericBackend) => backend.fromNumber(1)},
  {method: "parseInput", value: {kind: "number", value: Infinity}, call: (backend: NumericBackend) => backend.parseInput("1")},
  {method: "abs", value: {kind: "hostile", value: 1}, call: (backend: NumericBackend) => backend.abs({kind: "number", value: 1})},
  {method: "toApproxNumber", value: Infinity, call: (backend: NumericBackend) => backend.toApproxNumber({kind: "number", value: 1})},
  {method: "toCanonicalString", value: 7, call: (backend: NumericBackend) => backend.toCanonicalString({kind: "number", value: 1})},
  {method: "compare", value: 2, call: (backend: NumericBackend) => backend.compare({kind: "number", value: 1}, {kind: "number", value: 2})},
])("rejects invalid $method output at the host boundary", ({method, value, call}) => {
  const backend = createOwnedNumericBackend({...numberBackend, [method]: () => value} as NumericBackend);
  expect(() => call(backend)).toThrow(TypeError);
});
