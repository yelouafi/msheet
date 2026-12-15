import {expect, it} from "vitest";
import {CANVAS_CELL_FONT_FAMILY} from "../cell-text-font";
import {getPrintTextFontCss} from "../print-text-font";

it.each([
  ["Wingdings 2", 'italic bold 12pt "Wingdings 2"'],
  ["Bodoni 72", 'italic bold 12pt "Bodoni 72"'],
  ["Georgia", 'italic bold 12pt "Georgia"'],
])("quotes the single print family %s", (family, expected) => {
  expect(getPrintTextFontCss({family, sizePt: 12, weight: "bold", style: "italic"}))
    .toBe(expected);
});

it("preserves the default print font stack and already quoted families", () => {
  expect(getPrintTextFontCss({family: CANVAS_CELL_FONT_FAMILY, sizePt: 9.75, weight: "normal", style: "normal"}))
    .toBe('normal normal 9.75pt ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif');
  expect(getPrintTextFontCss({family: '"Wingdings 2"', sizePt: 12, weight: "bold", style: "italic"}))
    .toBe('italic bold 12pt "Wingdings 2"');
  expect(getPrintTextFontCss({family: "'Bodoni 72'", sizePt: 12, weight: "bold", style: "italic"}))
    .toBe("italic bold 12pt 'Bodoni 72'");
});

it("includes DOM line height only when requested, leaving the measurement font unchanged", () => {
  const font = {family: "Wingdings 2", sizePt: 12, weight: "bold", style: "italic"} as const;
  expect(getPrintTextFontCss(font, 1.25)).toBe('italic bold 12pt/1.25 "Wingdings 2"');
  expect(getPrintTextFontCss({...font, sizePt: 6}, 1.25)).toBe('italic bold 6pt/1.25 "Wingdings 2"');
  expect(getPrintTextFontCss(font)).toBe('italic bold 12pt "Wingdings 2"');
});
