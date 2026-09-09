import {expect, it, vi} from "vitest";
import {resolveNumericSeparators} from "../numeric";
const NativeNumberFormat = Intl.NumberFormat;
function observeNumberFormat() {
  return vi.spyOn(Intl, "NumberFormat").mockImplementation(function (locales, options) {return new NativeNumberFormat(locales, options);});
}

it("reuses an explicit locale without constructing a formatter again", () => {
  const spy = observeNumberFormat();
  try {
    const first = resolveNumericSeparators({locale: "de-DE-x-msheet"});
    expect(first).toEqual({decimalSeparator: ",", thousandsSeparator: "."});
    const calls = spy.mock.calls.length;
    expect(calls).toBe(1);
    for (let index = 0; index < 100; index++) expect(resolveNumericSeparators({locale: "de-DE-x-msheet"})).toEqual(first);
    expect(spy).toHaveBeenCalledTimes(calls);
    first.decimalSeparator = "changed";
    expect(resolveNumericSeparators({locale: "de-DE-x-msheet"}).decimalSeparator).toBe(",");
  } finally {spy.mockRestore();}
});

it("bounds arbitrary locale aliases and still applies caller separator overrides", () => {
  resolveNumericSeparators({locale: "en-US-x-evicted"});
  for (let index = 0; index < 65; index++) resolveNumericSeparators({locale: `en-US-x-cache-${index}`});
  const spy = observeNumberFormat();
  try {
    expect(resolveNumericSeparators({locale: "en-US-x-evicted", decimalSeparator: ":", thousandsSeparator: ":"}))
      .toEqual({decimalSeparator: ":", thousandsSeparator: ""});
    expect(spy).toHaveBeenCalledTimes(1);
    expect(() => resolveNumericSeparators({locale: "invalid_locale"})).toThrow(RangeError);
    expect(() => resolveNumericSeparators({locale: null as unknown as string})).toThrow(TypeError);
  } finally {spy.mockRestore();}
});

it("keeps resolving an omitted host locale and separates numbering systems", () => {
  const spy = observeNumberFormat();
  try {
    resolveNumericSeparators(); const calls = spy.mock.calls.length;
    resolveNumericSeparators(); expect(spy.mock.calls.length).toBeGreaterThan(calls);
    expect(resolveNumericSeparators({locale: "en-US-u-nu-arab"})).toEqual({decimalSeparator: "٫", thousandsSeparator: "٬"});
    expect(resolveNumericSeparators({locale: "en-US-u-nu-latn"})).toEqual({decimalSeparator: ".", thousandsSeparator: ","});
  } finally {spy.mockRestore();}
});
