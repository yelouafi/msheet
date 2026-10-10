import { expect, it, vi } from "vitest";
import { decodeDocumentFilteredRows } from "../features/document-filtered-rows";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));

it("strictly decodes complete exclusion maps and rejects ambiguous or foreign records", () => {
  const sheets = {s: {gridRows: 10}}, decode = (input: unknown) => decodeDocumentFilteredRows(input, sheets, budget());
  const input = {s: {2: true}}, captured = decode(input); input.s[2] = false;
  expect(captured).toEqual({s: {2: true}}); expect(Object.isFrozen(captured.s)).toBe(true);
  for (const value of [{}, {other: {}}, {s: {}, other: {}}, {s: {2: false}}, {s: {"02": true}}, {s: {10: true}}, {s: []}]) {
    expect(() => decode(value)).toThrow(TypeError);
  }
  const getter = vi.fn(() => ({})), accessors = {}; Object.defineProperty(accessors, "s", {get: getter});
  expect(() => decode(accessors)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentFilteredRows({s: {2: true, 3: true}}, sheets, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
