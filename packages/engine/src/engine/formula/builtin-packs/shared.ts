import type {
  FormulaFunctionDefinition,
  FormulaFunctionSignature,
} from "../function-definition";
import type { FormulaFunctionLocaleBundle } from "../function-locale-bundle";
import { BUILTIN_FORMULA_FUNCTION_LOCALE_BUNDLES } from "../function-locales";
import type { FormulaFunctionPack } from "../function-pack";
import { CORE_FUNCTION_SIGNATURES_BY_ID } from "../function-signature-registry";

function collectFunctionIds(
  functions: readonly FormulaFunctionDefinition[],
): Set<string> {
  return new Set(functions.map((definition) => definition.id));
}

function pickBuiltinLocaleBundles(
  functionIds: ReadonlySet<string>,
): readonly FormulaFunctionLocaleBundle[] {
  return BUILTIN_FORMULA_FUNCTION_LOCALE_BUNDLES.flatMap((bundle) => {
    const functions = Object.fromEntries(
      Object.entries(bundle.functions).filter(([functionId]) => functionIds.has(functionId)),
    );

    return Object.keys(functions).length > 0
      ? [{ ...bundle, functions }]
      : [];
  });
}

function pickBuiltinSignatures(
  functionIds: ReadonlySet<string>,
): Readonly<Record<string, FormulaFunctionSignature>> {
  return Object.fromEntries(
    Object.entries(CORE_FUNCTION_SIGNATURES_BY_ID).filter(([functionId]) => functionIds.has(functionId)),
  );
}

export function createBuiltinFormulaFunctionPack(
  name: string,
  functions: readonly FormulaFunctionDefinition[],
): FormulaFunctionPack {
  const functionIds = collectFunctionIds(functions);

  return {
    name,
    functions,
    localeBundles: pickBuiltinLocaleBundles(functionIds),
    signatures: pickBuiltinSignatures(functionIds),
  };
}

export function mergeFormulaFunctionPacks(
  name: string,
  packs: readonly FormulaFunctionPack[],
): FormulaFunctionPack {
  return {
    name,
    functions: packs.flatMap((pack) => pack.functions ?? []),
    localeBundles: packs.flatMap((pack) => pack.localeBundles ?? []),
    signatures: Object.assign({}, ...packs.map((pack) => pack.signatures ?? {})),
  };
}
