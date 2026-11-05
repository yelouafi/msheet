import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { runAuditCase, tokenize } from "./harness";

// The audit harness pins the en-US formula grammar and settings, so a suite
// gives the same results whatever the host default locale is.
function withDefaultLocale<T extends abstract new (...args: never[]) => object>(
  Original: T,
  locale: string,
): T {
  const Wrapped = function (this: unknown, locales?: unknown, options?: unknown) {
    return Reflect.construct(Original, [locales ?? locale, options]);
  };
  Object.setPrototypeOf(Wrapped, Original);
  return Wrapped as unknown as T;
}

beforeEach(() => {
  vi.stubGlobal("Intl", {
    ...Intl,
    NumberFormat: withDefaultLocale(Intl.NumberFormat, "fr-FR"),
    DateTimeFormat: withDefaultLocale(Intl.DateTimeFormat, "fr-FR"),
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
});

it("runs en-US audit cases unchanged under a fr-FR host default locale", () => {
  expect(new Intl.NumberFormat().resolvedOptions().locale).toBe("fr-FR");
  expect(new Intl.DateTimeFormat().resolvedOptions().locale).toBe("fr-FR");

  runAuditCase({ formula: '=MID("abcdef",2,3)', expected: "bcd" });
  runAuditCase({ formula: '=CONCAT(1.5,"|",1234.5)', expected: "1.5|1234.5" });
  expect(tokenize("SUM(1.5,2)").map((token) => token.value)).toEqual([
    "SUM", "(", "1.5", ",", "2", ")", "",
  ]);
});
