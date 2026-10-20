import { describe, expect, expectTypeOf, it } from "vitest";
import type { FormulaFunctionDefinition } from "../function-definition";
import type { FormulaFunctionPack } from "../function-pack";
import { createFormulaFunctionRegistry } from "../function-registry";
import { FormulaFunctionRegistry } from "../function-registry";

describe("FormulaFunctionRegistry ownership", () => {
  it("keeps construction mutators private and hardens the published shape", () => {
    const registry = createFormulaFunctionRegistry([]);
    expect("registerLocaleBundle" in registry).toBe(false);
    expect("#registerLocaleBundle" in registry).toBe(false);
    expect(Object.isFrozen(registry)).toBe(true);
    expect(Object.isFrozen(FormulaFunctionRegistry.prototype)).toBe(true);
    expect(Object.isFrozen(FormulaFunctionRegistry)).toBe(true);
    expect(() => Object.defineProperty(
      FormulaFunctionRegistry.prototype,
      "resolveFunctionId",
      { value: () => "hostile" },
    )).toThrow();
    expect(() => Object.defineProperty(registry, "hostile", { value: true }))
      .toThrow();
    expect(registry.resolveFunctionId("anything")).toBeNull();
  });

  it("owns and freezes definitions, signatures, locale metadata, and callable implementations", () => {
    const sourceImplementation: FormulaFunctionDefinition["impl"] = () => "stable";
    const sourceDefinition: FormulaFunctionDefinition = {
      id: "owned",
      canonicalName: "OWNED",
      category: "test",
      parameters: [{
        kind: "scalar",
        optional: true,
        defaultValue: { kind: "number", value: 7 },
      }],
      impl: sourceImplementation,
    };
    const sourceSignature = {
      parameters: [{
        id: "value",
        options: [{ value: "stable" }],
      }],
    } as const;
    const sourceLocaleEntry = {
      displayName: "Owned",
      parseNames: ["OwnedAlias"],
      parameters: {
        value: { label: "Stable label" },
      },
    };
    const sourcePack: FormulaFunctionPack = {
      functions: [sourceDefinition],
      signatures: { owned: sourceSignature },
      localeBundles: [{
        locale: "en",
        functions: { owned: sourceLocaleEntry },
      }],
    };

    const registry = createFormulaFunctionRegistry([sourcePack]);
    const registered = registry.getFunctionDefinition("owned")!;
    const locale = registry.getFunctionLocaleEntry("owned")!;

    expect(registered).not.toBe(sourceDefinition);
    expect(registered.impl).not.toBe(sourceImplementation);
    expect(registered.signature).not.toBe(sourceSignature);
    expect(locale).not.toBe(sourceLocaleEntry);
    expect(Object.isFrozen(registry)).toBe(true);
    expect(Object.isFrozen(registry.getFunctionDefinitions())).toBe(true);
    expect(Object.isFrozen(registered)).toBe(true);
    expect(Object.isFrozen(registered.parameters)).toBe(true);
    expect(Object.isFrozen(registered.parameters?.[0]?.defaultValue)).toBe(true);
    expect(Object.isFrozen(registered.signature)).toBe(true);
    expect(Object.isFrozen(registered.signature?.parameters)).toBe(true);
    expect(Object.isFrozen(registered.signature?.parameters[0]?.options)).toBe(true);
    expect(Object.isFrozen(locale)).toBe(true);
    expect(Object.isFrozen(locale.parseNames)).toBe(true);
    expect(Object.isFrozen(locale.parameters)).toBe(true);
    expect(Object.isFrozen(locale.parameters?.value)).toBe(true);

    if (false) {
      // @ts-expect-error Registry definitions are statically immutable.
      registered.impl = () => "hostile";
      // @ts-expect-error Nested signatures are statically immutable.
      registered.signature!.parameters[0]!.id = "hostile";
      const registeredDefault = registered.parameters![0]!.defaultValue!;
      if (typeof registeredDefault === "object" && registeredDefault !== null) {
        // @ts-expect-error Nested default values are statically immutable.
        registeredDefault.kind = "hostile";
      }
      // @ts-expect-error Locale metadata is statically immutable.
      locale.parameters!.value = "hostile";
    }

    expect(() => {
      (sourceDefinition as unknown as { impl: FormulaFunctionDefinition["impl"] }).impl = () => "hostile";
      sourceLocaleEntry.parseNames.push("HostileAlias");
      sourceLocaleEntry.parameters.value.label = "Hostile label";
      (sourceSignature.parameters[0] as unknown as { id: string }).id = "hostile";
    }).not.toThrow();

    expect(registered.impl([], {} as never, () => null)).toBe("stable");
    expect(registry.resolveFunctionId("HostileAlias")).toBeNull();
    expect(registry.getFunctionLocaleEntry("owned")?.parameters?.value)
      .toEqual({ label: "Stable label" });
    expect(registry.getFunctionDefinition("owned")?.signature?.parameters[0]?.id)
      .toBe("value");
    expectTypeOf(registered).toEqualTypeOf<FormulaFunctionDefinition>();
  });
});

it("retains only an implementation-owned frozen reference hook", () => {
  const impl: FormulaFunctionDefinition["impl"] = () => null;
  const hook: NonNullable<FormulaFunctionDefinition["referenceCall"]> = {implementation: impl, execute: () => ({kind: "evaluation", value: "reference"})};
  const definition = {id: "testref", canonicalName: "TESTREF", category: "test", impl, referenceCall: hook};
  const original = createFormulaFunctionRegistry([{functions: [definition]}]).getFunctionDefinition("testref")!;
  expect(original.referenceCall).toEqual(hook);
  expect(original.referenceCall).not.toBe(hook);
  expect(Object.isFrozen(original.referenceCall)).toBe(true);
  const replaced = createFormulaFunctionRegistry([{functions: [{...definition, impl: () => "replacement"}]}]).getFunctionDefinition("testref")!;
  expect(replaced.referenceCall).toBeUndefined();
});
