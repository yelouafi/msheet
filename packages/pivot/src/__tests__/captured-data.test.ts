import { describe, expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { capturePivotData } from "../captured-data";

describe("Pivot data ownership", () => {
  it("owns nested values, error instances, arrays and special record keys", () => {
    const error = new SpreadsheetError(ErrorType.REF, "Missing target");
    const input = Object.fromEntries([["__proto__", [{error, value: {kind: "number", value: 2}}]]]);
    const result = capturePivotData(input);
    expect(Object.hasOwn(result, "__proto__")).toBe(true);
    expect(Object.getPrototypeOf(result)).toBe(Object.prototype);
    result.__proto__[0]!.error.message = "Changed";
    result.__proto__[0]!.value.value = 3;
    expect(error.message).toBe("Missing target");
    expect(input.__proto__[0]!.value.value).toBe(2);
    expect(result.__proto__[0]!.error).toBeInstanceOf(SpreadsheetError);
  });

  it("rejects accessors without executing them and rejects unsupported authority", () => {
    let calls = 0;
    const input = Object.defineProperty({}, "value", {get() { calls++; return 1; }});
    expect(() => capturePivotData(input)).toThrow("accessors");
    expect(calls).toBe(0);
    expect(() => capturePivotData({value: () => 1})).toThrow("data values");
    expect(() => capturePivotData(new Map())).toThrow("plain records");
    const cycle: {self?: unknown} = {}; cycle.self = cycle;
    expect(() => capturePivotData(cycle)).toThrow("cycles");
  });
});
