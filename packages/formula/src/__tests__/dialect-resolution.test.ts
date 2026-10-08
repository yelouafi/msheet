import {expect, it, vi} from "vitest";
import {resolveFormulaDialect} from "../dialect";
import {tokenize} from "../tokenizer";

it("uses explicit canonical separators without consulting the host locale", () => {
  const spy = vi.spyOn(Intl, "NumberFormat").mockImplementation(() => {throw new Error("Unexpected host locale lookup");});
  try {
    expect(resolveFormulaDialect({decimalSeparator: "."})).toEqual({decimalSeparator: ".", argumentSeparator: ","});
    expect(resolveFormulaDialect({decimalSeparator: ","})).toEqual({decimalSeparator: ",", argumentSeparator: ";"});
    expect(tokenize("SUM(1.5,2)", {decimalSeparator: "."})).toHaveLength(7);
    expect(tokenize("SUM(1,5;2)", {decimalSeparator: ","})).toHaveLength(7);
    expect(spy).not.toHaveBeenCalled();
  } finally {spy.mockRestore();}
});

it("retains inferred separators, explicit overrides and invalid-locale rejection", () => {
  expect(resolveFormulaDialect({locale: "de-DE"})).toEqual({decimalSeparator: ",", argumentSeparator: ";"});
  expect(resolveFormulaDialect({locale: "de-DE", decimalSeparator: "."})).toEqual({decimalSeparator: ".", argumentSeparator: ","});
  expect(() => resolveFormulaDialect({locale: "invalid_locale", decimalSeparator: "."})).toThrow(RangeError);
});
