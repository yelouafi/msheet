import { expect, it } from "vitest";
import { normalizeLocaleSetting, normalizeCurrencySetting, resolveCurrencySymbol, resolveDefaultCurrencySymbol } from "../locale-settings";
it("shares currency fallback and explicit-symbol semantics without a workbook owner", () => {
  expect(resolveDefaultCurrencySymbol("fr-FR")).toBe("€");
  expect(resolveDefaultCurrencySymbol("en-US")).toBe("$");
  expect(resolveDefaultCurrencySymbol("invalid_locale")).toBe("$");
  expect(resolveCurrencySymbol("fr-FR", "custom\r\n")).toBe("custom");
  expect(resolveCurrencySymbol("fr-FR", "")).toBe("€");
  expect(normalizeCurrencySetting(undefined)).toBe("");
  expect(normalizeLocaleSetting(" fr-FR\n")).toBe("fr-FR");
});
