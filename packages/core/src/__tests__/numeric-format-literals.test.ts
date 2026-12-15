import {expect, it} from "vitest";
import {formatNumericForDisplay, protectNumericFormatLiterals} from "../numeric";

it.each([
  ['"0%"0.0" E0"', '0%12.5 E0'],
  ['0.0%"%0"', '1250.0%%0'],
  ['0.0"a""0"', '12.5a0'],
  ['0.0"\u0000a\u0000"', '12.5\u0000a\u0000'],
  [' 0.0 ', ' 12.5 '],
  ['0.0 ', '12.5 '],
  ['0.0" "', '12.5 '],
] as const)("keeps literal placeholders inert in %s", (pattern, expected) => {
  expect(formatNumericForDisplay({kind: "number", value: 12.5}, pattern, {locale: "en-US"})).toBe(expected);
});

it.each([undefined, '', '   ', '\t\n', 'unsupported'])("uses automatic numeric display for blank or unsupported pattern %s", pattern => {
  expect(formatNumericForDisplay({kind: 'number', value: 12.5}, pattern, {locale: 'en-US'})).toBe('12.5');
});

it("restores literal slices independently and repeatedly without token collisions", () => {
  const original = '"\u0000prefix 0"0.0"suffix %"';
  const protectedFormat = protectNumericFormatLiterals(original);
  expect(protectedFormat.restore(protectedFormat.pattern)).toBe(original);
  expect(protectedFormat.restore(protectedFormat.pattern)).toBe(original);
  const [prefix, suffix] = protectedFormat.pattern.split("0.0");
  expect(protectedFormat.restore(suffix, true)).toBe("suffix %");
  expect(protectedFormat.restore(prefix, true)).toBe("\u0000prefix 0");
});


it("reuses parsed marked patterns without retaining values or separators", () => {
  const pattern = '\"\u0000\"#,##0.00\" units\"';
  expect(formatNumericForDisplay({kind: "number", value: 1234.5}, pattern,
    {decimalSeparator: ".", thousandsSeparator: ","})).toBe("\u00001,234.50 units");
  expect(formatNumericForDisplay({kind: "number", value: -9876.25}, pattern,
    {decimalSeparator: ",", thousandsSeparator: "."})).toBe("-\u00009.876,25 units");
  expect(formatNumericForDisplay({kind: "number", value: 0}, pattern,
    {decimalSeparator: "|", thousandsSeparator: "_"})).toBe("\u00000|00 units");
  // Eviction must leave both the restored literals and automatic fallback intact.
  const outputs = Array.from({length: 130}, (_, index) => formatNumericForDisplay(
    {kind: "number", value: 5}, `0"${index}"`, {locale: "en-US"}));
  expect(outputs).toHaveLength(130); expect(outputs[0]).toBe("50"); expect(outputs[129]).toBe("5129");
  expect(formatNumericForDisplay({kind: "number", value: 1234.5}, pattern,
    {decimalSeparator: ".", thousandsSeparator: ","})).toBe("\u00001,234.50 units");
  expect(formatNumericForDisplay({kind: "number", value: 12.5}, "unsupported", {decimalSeparator: ","})).toBe("12,5");
});
