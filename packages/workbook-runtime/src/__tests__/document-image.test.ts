import { expect, it, vi } from "vitest";
import { decodeDocumentImage } from "../features/document-image";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown) => decodeDocumentImage(input, budget());

it("preserves supported image envelopes and optional metadata without interpreting pixels", () => {
  for (const contentType of ["image/png", "image/jpeg", "image/gif"]) for (const data of ["AA==", "AAE=", "AAEC", "/w==", "//8=", "////"]) {
    const input = {contentType, data, description: "", title: " Keep title "}, output = decode(input);
    expect(output).toEqual(input); expect(Object.isFrozen(output)).toBe(true);
    input.title = "Changed"; expect(output.title).toBe(" Keep title ");
  }
  expect(decode({contentType: "image/png", data: "AA=="})).not.toHaveProperty("title");
});

it("rejects malformed, noncanonical and data-URL encodings", () => {
  for (const data of ["", "A", "AA", "AAA", "====", "A===", "=AAA", "AA=A", "AB==", "AAB=", "AA-_", "AA==\n", " A==", "data:image/png;base64,AA=="]) {
    expect(() => decode({contentType: "image/png", data})).toThrow(TypeError);
  }
  for (const patch of [{contentType: "image/svg+xml"}, {data: 123}, {title: null}, {description: []}, {extra: true}]) {
    expect(() => decode({contentType: "image/png", data: "AA==", ...patch})).toThrow(TypeError);
  }
});

it("rejects accessors and reserves scan and byte budgets before traversal", () => {
  const getter = vi.fn(() => "AA=="), input = {contentType: "image/png"}; Object.defineProperty(input, "data", {get: getter});
  expect(() => decode(input)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  for (const options of [{maxMaterializedCells: 1}, {maxCellReads: 1}]) {
    expect(() => decodeDocumentImage({contentType: "image/png", data: "AAEC"}, budget(options))).toThrow("Calculation limit");
  }
});
