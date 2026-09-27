import {expect, it} from "vitest";
import {formatNumericForDisplay, protectNumericFormatLiterals} from "../numeric";

it.each([
  ['"0%"0.0" E0"', '0%12.5 E0'],
  ['0.0%"%0"', '1250.0%%0'],
  ['0.0"a""0"', '12.5a"0'],
  ['0.0"\u0000a\u0000"', '12.5\u0000a\u0000'],
] as const)("keeps literal placeholders inert in %s", (pattern, expected) => {
  expect(formatNumericForDisplay({kind: "number", value: 12.5}, pattern, {locale: "en-US"})).toBe(expected);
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
