import { describe, expect, it } from "vitest";
import { createCellDataFromInput, parseInput } from "../cell-input";
import type { CellData } from "@msheet/core/types";

describe("shared cell input semantics", () => {
  it("normalizes percent literals and owns supplied formats", () => {
    const format = { bold: true };
    const cell = createCellDataFromInput("12.5%", { locale: "en-US", format });
    format.bold = false;
    expect(cell.value).toEqual({ kind: "number", value: 0.125 });
    expect(cell.source).toEqual({ kind: "number", fractionDigits: 1, isPercent: true });
    expect(cell.format).toMatchObject({ bold: true, displayFormat: "0.#%", displayFormatSource: "auto" });
  });

  it("removes inferred formats but preserves explicit formats when reparsing", () => {
    const cell = createCellDataFromInput("5%");
    cell.input = "text";
    parseInput(cell);
    expect(cell.format?.displayFormat).toBeUndefined();
    const explicit: CellData = { input: "5%", value: null, format: { displayFormat: "0.00" } };
    parseInput(explicit);
    expect(explicit.format?.displayFormat).toBe("0.00");
  });

  it("normalizes localized numeric and boolean input", () => {
    expect(createCellDataFromInput("12,5", { locale: "fr-FR", decimalSeparator: "," }).value).toEqual({ kind: "number", value: 12.5 });
    expect(createCellDataFromInput("VRAI", { locale: "fr-FR" }).value).toBe(true);
  });

  it("canonicalizes formula syntax without evaluating it", () => {
    const cell = createCellDataFromInput("=1,5+2", { locale: "fr-FR", decimalSeparator: "," });
    expect(cell.input).toBe("=1.5+2");
    expect(cell.source).toEqual({ kind: "formula" });
    expect(cell.value).toBeNull();
  });
});
