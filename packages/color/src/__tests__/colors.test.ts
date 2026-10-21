import {describe, expect, it, expectTypeOf} from "vitest";
import {applyTint, colorSpecKey, colorSpecsEqual, normalizeColorSpec, normalizeColorTheme, resolveColor, resolvedColorHex, OFFICE_COLOR_THEME, type ColorSpec, type ResolvedColor} from "../index";

const palette = {colors: {lt1: "#112233", dk1: "#cc8844", lt2: "#6688aa", dk2: "#224466", accent1: "#336699", accent2: "#abcdef", accent3: "#123456", accent4: "#789abc", accent5: "#fedcba", accent6: "#987654", hlink: "#102030", folHlink: "#405060"}};
describe("authored and resolved colors", () => {
  it("resolves named slots from a complete independent palette and literal HSL tints", () => {
    const theme = normalizeColorTheme(palette);
    expect(Object.keys(theme.colors)).toHaveLength(12);
    expect(resolvedColorHex(resolveColor({kind: "theme", slot: "lt1"}, theme))).toBe("#112233");
    expect(resolvedColorHex(resolveColor({kind: "theme", slot: "dk1"}, theme))).toBe("#cc8844");
    expect(resolvedColorHex(resolveColor({kind: "theme", slot: "lt2"}, theme))).toBe("#6688aa");
    expect(resolvedColorHex(resolveColor({kind: "theme", slot: "dk2"}, theme))).toBe("#224466");
    expect(applyTint("#4472c4", 0.7999816888943144)).toBe("#d9e2f3");
    expect(applyTint("#404040", 0.5)).toBe("#9f9f9f");
    expect(applyTint("#404040", -0.5)).toBe("#202020");
    expect(applyTint("#336699", 0)).toBe("#336699");
    expect(applyTint("#336699", 1)).toBe("#ffffff");
    expect(applyTint("#336699", -1)).toBe("#000000");
    expect(applyTint("#336699", -0)).toBe("#336699");
    expect(resolvedColorHex(resolveColor({kind: "theme", slot: "dk1"}))).toBe("#000000");
    expect(Object.isFrozen(OFFICE_COLOR_THEME.colors)).toBe(true);
  });
  it("canonicalizes zero tint and compares authored values without conflating RGB twins", () => {
    expect(normalizeColorSpec({kind: "theme", slot: "accent1", tint: -0})).toEqual({kind: "theme", slot: "accent1"});
    expect(normalizeColorSpec(" #ABC ")).toBe("#aabbcc");
    expect(colorSpecKey("#4472c4")).toBe("rgb:#4472c4");
    expect(colorSpecKey({kind: "theme", slot: "accent1"})).toBe("theme:accent1:0");
    expect(colorSpecsEqual({kind: "theme", slot: "accent1", tint: 0}, {kind: "theme", slot: "accent1"})).toBe(true);
    expect(colorSpecsEqual("#4472c4", {kind: "theme", slot: "accent1"})).toBe(false);
    expectTypeOf<ResolvedColor>().not.toExtend<ColorSpec>();
    expectTypeOf<ResolvedColor>().not.toExtend<string>();
  });
  it("rejects malformed authored specs, palettes and tints", () => {
    const invalid = ["red", "#abcd", null, {kind: "theme", slot: "unknown"}, {kind: "theme", slot: "dk1", rgb: "#000000"}, ...[NaN, Infinity, -1.01, 1.01, "0"].map(tint => ({kind: "theme", slot: "dk1", tint}))];
    expect(invalid).toHaveLength(10);
    for (const input of invalid) expect(() => normalizeColorSpec(input)).toThrow(TypeError);
    expect(() => normalizeColorTheme({colors: {...palette.colors, dk1: undefined}})).toThrow(TypeError);
    expect(() => normalizeColorTheme({colors: {...palette.colors, extra: "#000000"}})).toThrow(TypeError);
    expect(() => normalizeColorTheme({colors: {...palette.colors, lt1: {kind: "theme", slot: "dk1"}}})).toThrow(TypeError);
    expect(() => applyTint("bad", 0)).toThrow(TypeError);
    expect(() => applyTint("#ffffff", NaN)).toThrow(TypeError);
  });
});
