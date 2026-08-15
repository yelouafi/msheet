import { describe, expect, it } from "vitest";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import {
  FORMULA_FUNCTION_DEFINITIONS,
  FORMULA_FUNCTION_PACK,
  FORMULA_FUNCTION_PACKS,
} from "../index";

const EXPECTED_PACK_ORDER = [
  "builtin-aggregates",
  "builtin-conversion",
  "builtin-date",
  "builtin-formatting",
  "builtin-information",
  "builtin-array",
  "builtin-reference",
  "builtin-lookup",
  "builtin-logical",
  "builtin-text",
  "builtin-math",
  "builtin-statistics",
  "builtin-financial",
  "builtin-array-reducers",
  "builtin-engineering",
  "builtin-matrix-algebra",
  "builtin-database",
] as const;

function functionIds(): string[] {
  return FORMULA_FUNCTION_DEFINITIONS.map((definition) => definition.id);
}

function expectNoDuplicates(values: readonly string[], label: string): void {
  const seen = new Set<string>();
  const duplicates = new Set<string>();
  for (const value of values) {
    if (seen.has(value)) duplicates.add(value);
    seen.add(value);
  }
  expect([...duplicates], `${label} duplicates`).toEqual([]);
}

function localeFunctionIds(locale: "en" | "fr"): string[] {
  return FORMULA_FUNCTION_PACK.localeBundles
    ?.filter((bundle) => bundle.locale === locale)
    .flatMap((bundle) => Object.keys(bundle.functions)) ?? [];
}

describe("formula packs full preset", () => {
  it("includes the expected family packs in order", () => {
    expect(FORMULA_FUNCTION_PACKS.map((pack) => pack.name)).toEqual(EXPECTED_PACK_ORDER);
  });

  it("covers every family-pack definition exactly once in the merged preset", () => {
    const familyFunctionIds = FORMULA_FUNCTION_PACKS.flatMap((pack) => (
      (pack.functions ?? []).map((definition) => definition.id)
    ));
    const mergedFunctionIds = FORMULA_FUNCTION_PACK.functions?.map((definition) => definition.id) ?? [];

    expectNoDuplicates(familyFunctionIds, "family function id");
    expect([...familyFunctionIds].sort()).toEqual(functionIds().sort());
    expect(mergedFunctionIds.sort()).toEqual(functionIds().sort());
  });

  it("has no duplicate canonical names across the composed preset", () => {
    expectNoDuplicates(
      FORMULA_FUNCTION_DEFINITIONS.map((definition) => definition.canonicalName.toUpperCase()),
      "canonical name",
    );
  });

  it("provides signatures for every composed function", () => {
    expect(Object.keys(FORMULA_FUNCTION_PACK.signatures ?? {}).sort()).toEqual(
      functionIds().sort(),
    );
  });

  it.each(["en", "fr"] as const)(
    "provides %s locale metadata for every composed function",
    (locale) => {
      const ids = localeFunctionIds(locale);
      expectNoDuplicates(ids, `${locale} locale function id`);
      expect(ids.sort()).toEqual(functionIds().sort());
    },
  );

  it("resolves representative localized function names through the full registry", () => {
    const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);

    expect(registry.resolveFunctionDefinition("SOMME")?.id).toBe("sum");
    expect(registry.resolveFunctionDefinition("RECHERCHEV")?.id).toBe("vlookup");
    expect(registry.resolveFunctionDefinition("SERIE.JOUR.OUVRE")?.id).toBe("workday");
    expect(registry.getLocalizedFunctionName("sum", "fr")).toBe("SOMME");
  });
});
