// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {getPrintTextFontCss} from "@msheet/renderer";
afterEach(() => {vi.restoreAllMocks(); vi.resetModules();});
it("measures with the printed font and caches separate font/text widths", async () => {
  const context = {font: "", measureText(text: string) {return {width: this.font.includes("bold") ? text.length * 10 : text.length * 8};}};
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const {measurePrintTextWidthPx} = await import("../workbook-print-text-measurement");
  const font = {family: "Georgia", sizePt: 12, weight: "normal", style: "italic"} as const;
  expect(getPrintTextFontCss(font)).toBe('italic normal 12pt "Georgia"');
  expect(measurePrintTextWidthPx("text", font)).toBe(32);
  expect(context.font).toBe('italic normal 12pt "Georgia"');
  expect(measurePrintTextWidthPx("text", {...font, weight: "bold"})).toBe(40);
  expect(context.font).toBe('italic bold 12pt "Georgia"');
  context.measureText = () => ({width: 999});
  expect(measurePrintTextWidthPx("text", font)).toBe(32);
  expect(measurePrintTextWidthPx("text", {...font, weight: "bold"})).toBe(40);
  expect(measurePrintTextWidthPx("other", font)).toBe(999);
});
it("fails explicitly when a 2D context is unavailable", async () => {
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(null);
  const {measurePrintTextWidthPx} = await import("../workbook-print-text-measurement");
  expect(() => measurePrintTextWidthPx("text", {family: "Georgia", sizePt: 12, weight: "normal", style: "normal"}))
    .toThrow("Print text measurement requires a 2D canvas context.");
});

it("caches identical text separately for size, family and style alone", async () => {
  const measuredWidths: Record<string, number> = {
    'normal normal 12pt "Georgia"': 32,
    'normal normal 6pt "Georgia"': 16,
    'normal normal 12pt "Arial"': 28,
    'italic normal 12pt "Georgia"': 36,
  };
  const context = {font: "", measureText() {return {width: measuredWidths[this.font]!};}};
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const {measurePrintTextWidthPx} = await import("../workbook-print-text-measurement");
  const base = {family: "Georgia", sizePt: 12, weight: "normal", style: "normal"} as const;
  const fonts = [base, {...base, sizePt: 6}, {...base, family: "Arial"}, {...base, style: "italic" as const}];
  expect(fonts.map(font => measurePrintTextWidthPx("text", font))).toEqual([32, 16, 28, 36]);
  context.measureText = () => ({width: 999});
  expect(fonts.map(font => measurePrintTextWidthPx("text", font))).toEqual([32, 16, 28, 36]);
});
