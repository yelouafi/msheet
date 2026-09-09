import {expect, it, vi} from "vitest";
import {translateFormulaReferences} from "../reference-transform";

it("translates canonical relative references under a comma-decimal host locale", () => {
  const NativeNumberFormat = Intl.NumberFormat;
  const spy = vi.spyOn(Intl, "NumberFormat").mockImplementation(function (locale, options) {
    return new NativeNumberFormat(locale === undefined ? "de-DE" : locale, options);
  });
  try {
    expect(translateFormulaReferences('=SUM(A1,1.5,$B$2,"A1")', 1, 1)).toBe('=SUM(B2,1.5,$B$2,"A1")');
    expect(translateFormulaReferences('=SUM(A1:B2,1.5)', -1, 0)).toBe('=SUM(#REF!,1.5)');
  } finally {spy.mockRestore();}
});
