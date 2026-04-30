import { describe, expect, it } from "vitest";
import * as aggregatesPackModule from "@msheet/formula-pack-aggregates";
import * as arrayPackModule from "@msheet/formula-pack-array";
import * as arrayReducersPackModule from "@msheet/formula-pack-array-reducers";
import * as conversionPackModule from "@msheet/formula-pack-conversion";
import * as databasePackModule from "@msheet/formula-pack-database";
import * as datePackModule from "@msheet/formula-pack-date";
import * as engineeringPackModule from "@msheet/formula-pack-engineering";
import * as financialPackModule from "@msheet/formula-pack-financial";
import * as informationPackModule from "@msheet/formula-pack-information";
import * as logicalPackModule from "@msheet/formula-pack-logical";
import * as lookupPackModule from "@msheet/formula-pack-lookup";
import * as mathPackModule from "@msheet/formula-pack-math";
import * as matrixAlgebraPackModule from "@msheet/formula-pack-matrix-algebra";
import * as referencePackModule from "@msheet/formula-pack-reference";
import * as statisticsPackModule from "@msheet/formula-pack-statistics";
import * as textPackModule from "@msheet/formula-pack-text";
import {
  BUILTIN_FORMULA_FUNCTION_DEFINITIONS,
  BUILTIN_FORMULA_FUNCTION_PACK,
  BUILTIN_FORMULA_FUNCTION_PACKS,
} from "../../builtin-function-pack";
import { createFormulaFunctionRegistry } from "../../function-registry";

const EXTRACTED_BUILTIN_PACK_NAMES = [
  "builtin-aggregates",
  "builtin-array",
  "builtin-array-reducers",
  "builtin-conversion",
  "builtin-database",
  "builtin-date",
  "builtin-engineering",
  "builtin-financial",
  "builtin-information",
  "builtin-logical",
  "builtin-lookup",
  "builtin-math",
  "builtin-matrix-algebra",
  "builtin-reference",
  "builtin-statistics",
  "builtin-text",
] as const;

function getBuiltinPack(name: string) {
  const pack = BUILTIN_FORMULA_FUNCTION_PACKS.find((entry) => entry.name === name);
  if (!pack) {
    throw new Error(`Missing builtin pack "${name}"`);
  }
  return pack;
}

function expectPackLocaleAndSignatureCoverage(name: string): void {
  const pack = getBuiltinPack(name);
  const functionIds = (pack.functions ?? []).map((definition) => definition.id).sort();

  expect(Object.keys(pack.signatures ?? {}).sort()).toEqual(functionIds);

  for (const locale of ["en", "fr"] as const) {
    const bundle = pack.localeBundles?.find((entry) => entry.locale === locale);
    expect(bundle).toBeDefined();
    expect(Object.keys(bundle?.functions ?? {}).sort()).toEqual(functionIds);

    for (const functionId of functionIds) {
      const parameterIds = pack.signatures?.[functionId]?.parameters.map((parameter) => parameter.id) ?? [];
      expect(Object.keys(bundle?.functions[functionId]?.parameters ?? {}).sort()).toEqual(
        parameterIds.sort(),
      );
    }
  }
}

describe("builtin function packs", () => {
  it("keeps extracted pack public exports minimal", () => {
    expect(Object.keys(aggregatesPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(arrayPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(arrayReducersPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(conversionPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(databasePackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(datePackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(engineeringPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(financialPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(informationPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(logicalPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(lookupPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(mathPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(matrixAlgebraPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(referencePackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(statisticsPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
    expect(Object.keys(textPackModule).sort()).toEqual(["FORMULA_FUNCTION_PACK"]);
  });

  it("cover every builtin definition exactly once across family packs", () => {
    const familyFunctionIds = BUILTIN_FORMULA_FUNCTION_PACKS.flatMap((pack) => (
      (pack.functions ?? []).map((definition) => definition.id)
    ));

    expect(new Set(familyFunctionIds).size).toBe(familyFunctionIds.length);
    expect([...familyFunctionIds].sort()).toEqual(
      BUILTIN_FORMULA_FUNCTION_DEFINITIONS.map((definition) => definition.id).sort(),
    );
    expect(BUILTIN_FORMULA_FUNCTION_PACK.functions?.length).toBe(
      BUILTIN_FORMULA_FUNCTION_DEFINITIONS.length,
    );
  });

  it.each(EXTRACTED_BUILTIN_PACK_NAMES)(
    "provides signatures and locale metadata for every function in %s",
    (packName) => {
      expectPackLocaleAndSignatureCoverage(packName);
    },
  );

  it("provides French display names for every financial function", () => {
    const pack = getBuiltinPack("builtin-financial");
    const bundle = pack.localeBundles?.find((entry) => entry.locale === "fr");
    expect(bundle).toBeDefined();

    for (const definition of pack.functions ?? []) {
      expect(bundle?.functions[definition.id]?.displayName).toBeTruthy();
    }
  });

  it("keeps aggregate pack locale and signature metadata self-contained", () => {
    expectPackLocaleAndSignatureCoverage("builtin-aggregates");

    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-aggregates")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("SUM")?.id).toBe("sum");
    expect(registry.resolveFunctionDefinition("SOMME")?.id).toBe("sum");
    expect(registry.resolveFunctionDefinition("POURCENT.DE")?.id).toBe("percentof");
    expect(registry.getLocalizedFunctionName("sum", "fr")).toBe("SOMME");
    expect(registry.getFunctionDefinition("sum")?.signature?.parameters).toEqual([
      { id: "number1" },
      { id: "number2", optional: true },
    ]);
  });

  it("keeps lookup pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-lookup")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("HLOOKUP")?.id).toBe("hlookup");
    expect(registry.resolveFunctionDefinition("RECHERCHEH")?.id).toBe("hlookup");
    expect(registry.getLocalizedFunctionName("hlookup", "fr")).toBe("RECHERCHEH");
    expect(registry.getFunctionDefinition("hlookup")?.signature?.parameters).toEqual([
      { id: "lookup_value" },
      { id: "table_array" },
      { id: "row_index_num" },
      { id: "range_lookup", optional: true },
    ]);
  });

  it("keeps array pack locale aliases and signatures self-contained", () => {
    expectPackLocaleAndSignatureCoverage("builtin-array");

    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-array")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("DANSCOL")?.id).toBe("tocol");
    expect(registry.resolveFunctionDefinition("ASSEMB.H")?.id).toBe("hstack");
    expect(registry.resolveFunctionDefinition("TABLEAU.ALEAT")?.id).toBe("randarray");
    expect(registry.getLocalizedFunctionName("randarray", "fr")).toBe("TABLEAU.ALEA");
    expect(registry.getFunctionDefinition("sort")?.signature?.parameters).toEqual([
      { id: "array" },
      { id: "sort_index", optional: true },
      { id: "sort_order", optional: true },
      { id: "by_col", optional: true },
    ]);
    expect(registry.getFunctionDefinition("hstack")?.signature).toEqual({
      parameters: [
        { id: "array1" },
        { id: "array2", optional: true },
      ],
      repeatableParameterStart: 1,
    });
    expect(registry.getFunctionDefinition("map")?.signature).toEqual({
      parameters: [
        { id: "array1" },
        { id: "lambda_or_array2" },
      ],
      repeatableParameterStart: 1,
    });
  });

  it("keeps array reducer pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-array-reducers")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("FREQUENCE")?.id).toBe("frequency");
    expect(registry.getLocalizedFunctionName("frequency", "fr")).toBe("FREQUENCE");
    expect(registry.getFunctionDefinition("array_constrain")?.signature?.parameters).toEqual([
      { id: "input_range" },
      { id: "num_rows" },
      { id: "num_cols" },
    ]);
    expect(registry.getFunctionDefinition("flatten")?.signature).toEqual({
      parameters: [
        { id: "range1" },
        { id: "range2", optional: true },
      ],
      repeatableParameterStart: 1,
    });
    expect(registry.getFunctionDefinition("sumxmy2")?.signature?.parameters).toEqual([
      { id: "array_x" },
      { id: "array_y" },
    ]);
  });

  it("keeps reference pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-reference")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("DECALER")?.id).toBe("offset");
    expect(registry.getLocalizedFunctionName("offset", "fr")).toBe("DECALER");
    expect(registry.getFunctionDefinition("offset")?.signature?.parameters).toEqual([
      { id: "reference" },
      { id: "rows" },
      { id: "cols" },
      { id: "height", optional: true },
      { id: "width", optional: true },
    ]);
    expect(registry.getFunctionDefinition("offset")?.category).toBe("reference");
    expect(registry.getFunctionDefinition("formulatext")?.category).toBe("reference");
    expect(registry.getFunctionDefinition("lookup")?.category).toBe("lookup");
  });

  it("keeps logical pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-logical")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("SI")?.id).toBe("if");
    expect(registry.resolveFunctionDefinition("ET")?.id).toBe("and");
    expect(registry.resolveFunctionDefinition("FAUX")?.id).toBe("false");
    expect(registry.getLocalizedFunctionName("if", "fr")).toBe("SI");
    expect(registry.getFunctionDefinition("if")?.signature?.parameters).toEqual([
      { id: "logical_test" },
      { id: "value_if_true" },
      { id: "value_if_false", optional: true },
    ]);
    expect(registry.getFunctionDefinition("xor")?.signature).toEqual({
      parameters: [
        { id: "logical1" },
        { id: "logical2", optional: true },
      ],
      repeatableParameterStart: 1,
    });
  });

  it("keeps information pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-information")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("TYPE.ERREUR")?.id).toBe("errortype");
    expect(registry.resolveFunctionDefinition("ESTNUM")?.id).toBe("isnumber");
    expect(registry.resolveFunctionDefinition("ESTFORMULE")?.id).toBe("isformula");
    expect(registry.getLocalizedFunctionName("isnumber", "fr")).toBe("ESTNUM");
    expect(registry.getFunctionDefinition("errortype")?.signature?.parameters).toEqual([
      { id: "error_val" },
    ]);
    expect(registry.getFunctionDefinition("isformula")?.signature?.parameters).toEqual([
      { id: "reference" },
    ]);
    expect(registry.getFunctionDefinition("iseven")?.signature?.parameters).toEqual([
      { id: "number" },
    ]);
  });

  it("keeps conversion pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-conversion")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("DATEVAL")?.id).toBe("datevalue");
    expect(registry.resolveFunctionDefinition("CNUM")?.id).toBe("value");
    expect(registry.getLocalizedFunctionName("timevalue", "fr")).toBe("TEMPSVAL");
    expect(registry.getFunctionDefinition("numbervalue")?.signature?.parameters).toEqual([
      { id: "text" },
      { id: "decimal_separator", optional: true },
      { id: "group_separator", optional: true },
    ]);
    expect(registry.getFunctionDefinition("bin2hex")?.signature?.parameters).toEqual([
      { id: "number" },
      { id: "places", optional: true },
    ]);
  });

  it("keeps date pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-date")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("AUJOURDHUI")?.id).toBe("today");
    expect(registry.resolveFunctionDefinition("SERIE.JOUR.OUVRE.INTL")?.id).toBe("workday_intl");
    expect(registry.getLocalizedFunctionName("networkdays", "fr")).toBe("NB.JOURS.OUVRES");
    expect(registry.getFunctionDefinition("networkdays_intl")?.signature?.parameters).toEqual([
      { id: "start_date" },
      { id: "end_date" },
      { id: "weekend", optional: true },
      { id: "holidays", optional: true },
    ]);
    expect(registry.getFunctionDefinition("epochtodate")?.signature?.parameters).toEqual([
      { id: "timestamp" },
      { id: "unit", optional: true },
    ]);
  });

  it("keeps database pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-database")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("DSUM")?.id).toBe("dsum");
    expect(registry.resolveFunctionDefinition("BDSOMME")?.id).toBe("dsum");
    expect(registry.resolveFunctionDefinition("BDMOYENNE")?.id).toBe("daverage");
    expect(registry.getLocalizedFunctionName("dget", "fr")).toBe("BDLIRE");
    expect(registry.getFunctionDefinition("dsum")?.signature?.parameters).toEqual([
      { id: "database" },
      { id: "field" },
      { id: "criteria" },
    ]);
    expect(registry.getFunctionDefinition("dcount")?.signature?.parameters).toEqual([
      { id: "database" },
      { id: "field", optional: true },
      { id: "criteria" },
    ]);
  });

  it("keeps engineering pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-engineering")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("CONVERT")?.id).toBe("convert");
    expect(registry.resolveFunctionDefinition("COMPLEXE.MODULE")?.id).toBe("imabs");
    expect(registry.getLocalizedFunctionName("complex", "fr")).toBe("COMPLEXE");
    expect(registry.getFunctionDefinition("convert")?.signature?.parameters).toEqual([
      { id: "number" },
      { id: "from_unit" },
      { id: "to_unit" },
    ]);
    expect(registry.getFunctionLocaleEntry("convert", "fr")?.parameters).toEqual({
      number: { label: "nombre" },
      from_unit: { label: "de_unité" },
      to_unit: { label: "à_unité" },
    });
    expect(registry.getFunctionLocaleEntry("complex", "fr")?.parameters).toEqual({
      real_num: { label: "partie_réelle" },
      i_num: { label: "partie_imaginaire" },
      suffix: { label: "suffixe" },
    });
    expect(registry.getFunctionDefinition("imsum")?.signature).toEqual({
      parameters: [
        { id: "inumber1" },
        { id: "inumber2", optional: true },
      ],
      repeatableParameterStart: 1,
    });
    expect(registry.getFunctionDefinition("besselj")?.signature?.parameters).toEqual([
      { id: "x" },
      { id: "n" },
    ]);
  });

  it("keeps math pack locale aliases self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-math")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("CEILING.MATHS")?.id).toBe("ceiling_math");
    expect(registry.resolveFunctionDefinition("PLAFOND.MATH")?.id).toBe("ceiling_math");
    expect(registry.getLocalizedFunctionName("ceiling_math", "fr")).toBe("PLAFOND.MATH");
  });

  it("keeps matrix algebra pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-matrix-algebra")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("MMULT")?.id).toBe("mmult");
    expect(registry.resolveFunctionDefinition("PRODUITMAT")?.id).toBe("mmult");
    expect(registry.resolveFunctionDefinition("DETERMAT")?.id).toBe("mdeterm");
    expect(registry.resolveFunctionDefinition("INVERSEMAT")?.id).toBe("minverse");
    expect(registry.getLocalizedFunctionName("mmult", "fr")).toBe("PRODUITMAT");
    expect(registry.getFunctionDefinition("mmult")?.signature?.parameters).toEqual([
      { id: "array1" },
      { id: "array2" },
    ]);
    expect(registry.getFunctionDefinition("mdeterm")?.signature?.parameters).toEqual([
      { id: "array" },
    ]);
    expect(registry.getFunctionDefinition("minverse")?.category).toBe("array");
  });

  it("keeps statistics pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-statistics")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("FORECAST.LINEAR")?.id).toBe("forecast");
    expect(registry.resolveFunctionDefinition("PREVISION.ETS")?.id).toBe("forecast.ets");
    expect(registry.resolveFunctionDefinition("COVAR")?.id).toBe("covariance_p");
    expect(registry.getLocalizedFunctionName("PERCENTILE.INC", "fr")).toBe("CENTILE.INCLURE");
    expect(registry.getLocalizedFunctionName("forecast.ets.confint", "fr")).toBe(
      "PREVISION.ETS.INTERVALLE.CONFIANCE",
    );
    expect(registry.getFunctionDefinition("forecast.ets")?.signature?.parameters).toEqual([
      { id: "target_date" },
      { id: "values" },
      { id: "timeline" },
      { id: "seasonality", optional: true },
      { id: "data_completion", optional: true },
      { id: "aggregation", optional: true },
    ]);
    expect(registry.getFunctionLocaleEntry("forecast.ets", "fr")?.parameters).toEqual({
      target_date: { label: "date_cible" },
      values: { label: "valeurs" },
      timeline: { label: "chronologie" },
      seasonality: { label: "caractère_saisonnier" },
      data_completion: { label: "saisie_semiautomatique_données" },
      aggregation: { label: "agrégation" },
    });
    expect(registry.getFunctionDefinition("var_s")?.signature).toEqual({
      parameters: [
        { id: "number1" },
        { id: "number2", optional: true },
      ],
      repeatableParameterStart: 1,
    });

    const frenchBundle = getBuiltinPack("builtin-statistics").localeBundles?.find(
      (bundle) => bundle.locale === "fr",
    );
    for (const definition of getBuiltinPack("builtin-statistics").functions ?? []) {
      expect(frenchBundle?.functions[definition.id]?.displayName).toBeTruthy();
    }
  });

  it("keeps text pack locale aliases and signatures self-contained", () => {
    const registry = createFormulaFunctionRegistry(
      [getBuiltinPack("builtin-text")],
      { includeBuiltin: false },
    );

    expect(registry.resolveFunctionDefinition("CONCAT")?.id).toBe("concatenate");
    expect(registry.resolveFunctionDefinition("GAUCHE")?.id).toBe("left");
    expect(registry.resolveFunctionDefinition("TEXTEAVANT")?.id).toBe("textbefore");
    expect(registry.getLocalizedFunctionName("textjoin", "fr")).toBe("JOINDRE.TEXTE");
    expect(registry.getFunctionDefinition("textjoin")?.signature).toEqual({
      parameters: [
        { id: "delimiter" },
        { id: "ignore_empty" },
        { id: "text1" },
        { id: "text2", optional: true },
      ],
      repeatableParameterStart: 3,
    });
    expect(registry.getFunctionDefinition("find")?.signature?.parameters).toEqual([
      { id: "find_text" },
      { id: "within_text" },
      { id: "start_num", optional: true },
    ]);
    expect(registry.getFunctionDefinition("regexreplace")?.signature?.parameters).toEqual([
      { id: "text" },
      { id: "regular_expression" },
      { id: "replacement" },
      { id: "occurrence", optional: true },
      { id: "case_sensitivity", optional: true },
    ]);
  });
});
