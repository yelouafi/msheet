import {OFFICE_COLOR_THEME, normalizeColorSpec, colorSpecsEqual, resolveColor, resolvedColorHex, type ColorSpec, type ResolvedColor} from "../colors";
import {normalizeCellFormat, normalizeConcreteCellFormat} from "../cell-format";
import { describe, expect, expectTypeOf, it } from "vitest";
import {
  MAX_DOCUMENT_CUSTOM_COLORS,
  normalizeDocumentColor,
  normalizeDocumentCustomColors,
  rememberDocumentCustomColor,
} from "../document-colors";

describe("document colors", () => {
  it("normalizes supported hex colors", () => {
    expect(normalizeDocumentColor(" #ABC ")).toBe("#aabbcc");
    expect(normalizeDocumentColor("#A1b2C3")).toBe("#a1b2c3");
  });

  it("rejects empty, non-string, and unsupported color inputs", () => {
    expect(normalizeDocumentColor("")).toBeUndefined();
    expect(normalizeDocumentColor("red")).toBeUndefined();
    expect(normalizeDocumentColor("#abcd")).toBeUndefined();
    expect(normalizeDocumentColor(null)).toBeUndefined();
    expect(normalizeDocumentColor(undefined)).toBeUndefined();
  });

  it("normalizes custom colors with stable order, dedupe, and limit", () => {
    const colors = [
      "#ABC",
      "invalid",
      "#aabbcc",
      "#112233",
      ...Array.from({ length: MAX_DOCUMENT_CUSTOM_COLORS + 2 }, (_, index) => (
        `#${String(index + 1).padStart(6, "0")}`
      )),
    ];

    const normalized = normalizeDocumentCustomColors(colors);

    expect(normalized).toHaveLength(MAX_DOCUMENT_CUSTOM_COLORS);
    expect(normalized[0]).toBe("#aabbcc");
    expect(normalized[1]).toBe("#112233");
    expect(new Set(normalized).size).toBe(normalized.length);
  });

  it("remembers valid custom colors at the front", () => {
    expect(rememberDocumentCustomColor(["#112233", "#abcdef"], "#ABC")).toEqual([
      "#aabbcc",
      "#112233",
      "#abcdef",
    ]);
    expect(rememberDocumentCustomColor(["#112233", "#abcdef"], "#ABCDEF")).toEqual([
      "#abcdef",
      "#112233",
    ]);
    expect(rememberDocumentCustomColor(["#112233"], "not-a-color")).toEqual(["#112233"]);
  });
});

it("the core color boundary keeps authored references, opaque resolved values and concrete CF colors distinct", () => {
  expectTypeOf<ResolvedColor>().not.toExtend<ColorSpec>();
  const raw = normalizeCellFormat({textColor: normalizeColorSpec({kind: "theme", slot: "dk1", tint: 0.5})});
  expect(raw).toEqual({textColor: {kind: "theme", slot: "dk1", tint: 0.5}});
  const palette = {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}};
  expect(resolvedColorHex(resolveColor(raw!.textColor!, palette))).toBe("#9f9f9f");
  expect(colorSpecsEqual(raw!.textColor!, {kind: "theme", slot: "dk1", tint: 0.5})).toBe(true);
  expect(colorSpecsEqual(raw!.textColor!, "#9f9f9f")).toBe(false);
  expect(normalizeColorSpec({kind: "theme", slot: "dk1", tint: -0})).toEqual({kind: "theme", slot: "dk1"});
  expect(normalizeConcreteCellFormat({textColor: "#ABC"})).toEqual({textColor: "#aabbcc"});
  expect(() => normalizeConcreteCellFormat({textColor: "red"})).toThrow("Invalid RGB color.");
  expect(raw).toEqual({textColor: {kind: "theme", slot: "dk1", tint: 0.5}});
});
