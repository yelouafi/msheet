import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
  FormulaFunctionSignatureOptionAnnotation,
  FormulaFunctionSignatureParameterOption,
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameter,
} from "./function-definition";
import {
  getFunctionLocaleEntry,
  getFunctionLocaleParameterIds,
} from "./function-locale-registry";
import {
  resolveFormulaLocale,
  type SupportedFormulaLocale,
} from "./formula-locale";
import {
  resolveFunctionSignatureParameter,
  resolveFunctionSignatureParameterIndex,
} from "./function-signature-registry";
import type { FormulaFunctionResolutionOptions } from "./function-registry";
import { getFunctionDefinition, getLocalizedFunctionName } from "./functions";

export interface LocalizedFormulaFunctionSignatureParameter {
  id: string;
  label: string;
  optional: boolean;
  options?: readonly LocalizedFormulaFunctionSignatureParameterOption[];
}

export interface LocalizedFormulaFunctionSignature {
  functionId: string;
  displayName: string;
  parameters: readonly LocalizedFormulaFunctionSignatureParameter[];
  repeatableParameterStart: number | null;
}

export interface LocalizedFormulaFunctionSignatureParameterOption {
  value: string;
  label: string;
  annotation?: FormulaFunctionSignatureOptionAnnotation;
}

const GENERIC_PARAMETER_LABELS: Readonly<
  Record<SupportedFormulaLocale, Readonly<Record<string, string>>>
> = {
  en: {},
  fr: {
    abs_num: "no_abs",
    date: "date",
    date_text: "texte_date",
    days: "jours",
    decimal_separator: "separateur_decimal",
    array: "matrice",
    criteria: "critere",
    criteria_range: "plage_critere",
    end_date: "date_fin",
    find_text: "texte_cherche",
    function_num: "no_fonction",
    group_separator: "separateur_groupe",
    holidays: "jours_feries",
    hour: "heure",
    method: "methode",
    min_length: "longueur_min",
    months: "mois",
    new_text: "nouveau_texte",
    num_chars: "no_car",
    num_digits: "no_chiffres",
    logical_test: "test_logique",
    lookup_array: "matrice_cherchee",
    lookup_value: "valeur_cherchee",
    match_mode: "mode_correspondance",
    max_range: "plage_max",
    min_range: "plage_min",
    number_times: "nombre_fois",
    old_text: "ancien_texte",
    number: "nombre",
    order: "ordre",
    radix: "base",
    range: "plage",
    ref: "ref",
    return_array: "matrice_retour",
    return_type: "type_retour",
    row_num: "no_lig",
    search_mode: "mode_recherche",
    second: "seconde",
    serial_number: "no_serie",
    sheet_text: "texte_feuille",
    start_date: "date_debut",
    start_num: "no_depart",
    subset: "sous_ensemble",
    sum_range: "plage_somme",
    total: "total",
    text: "texte",
    time_text: "texte_heure",
    unit: "unite",
    value: "valeur",
    value_if_error: "valeur_si_erreur",
    value_if_false: "valeur_si_faux",
    value_if_na: "valeur_si_na",
    value_if_true: "valeur_si_vrai",
    weekend: "weekend",
    within_text: "dans_texte",
  },
};

function localizeGenericParameterId(
  parameterId: string,
  locale: SupportedFormulaLocale,
): string | null {
  const dictionary = GENERIC_PARAMETER_LABELS[locale];
  if (dictionary[parameterId]) {
    return dictionary[parameterId] ?? null;
  }

  const match = parameterId.match(/^(.*?)(\d+)$/);
  if (!match) return null;

  const [, baseId, suffix] = match;
  const localizedBase = dictionary[baseId ?? ""];
  return localizedBase ? `${localizedBase}${suffix}` : null;
}

function getSynthesizedParameterBaseLabel(
  parameter: FormulaFunctionParameter,
): string {
  switch (parameter.kind) {
    case "numeric":
    case "approx-number":
    case "strict-approx-number":
    case "count":
    case "truncated":
    case "non-negative-truncated":
      return "number";
    default:
      return "value";
  }
}

function synthesizeParameterIds(
  parameters: readonly FormulaFunctionParameter[],
): string[] {
  const baseLabels = parameters.map(getSynthesizedParameterBaseLabel);
  const counts = new Map<string, number>();
  for (const baseLabel of baseLabels) {
    counts.set(baseLabel, (counts.get(baseLabel) ?? 0) + 1);
  }

  const seen = new Map<string, number>();
  return baseLabels.map((baseLabel) => {
    const count = counts.get(baseLabel) ?? 0;
    if (count <= 1) return baseLabel;

    const nextCount = (seen.get(baseLabel) ?? 0) + 1;
    seen.set(baseLabel, nextCount);
    return `${baseLabel}${nextCount}`;
  });
}

function synthesizeFunctionSignature(
  definition: FormulaFunctionDefinition | undefined,
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionSignature | null {
  if (!definition || !definition.parameters) return null;
  if (definition.id.endsWith(".vectorized")) return null;

  const localeParameterIds = getFunctionLocaleParameterIds(definition.id, options);
  const synthesizedParameterIds = synthesizeParameterIds(definition.parameters);
  const signatureParameterIds = localeParameterIds.length === definition.parameters.length
    ? localeParameterIds
    : definition.parameters.map((parameter, index) => (
      parameter.signatureId ?? synthesizedParameterIds[index] ?? `value${index + 1}`
    ));

  return {
    parameters: definition.parameters.map((parameter, index) => ({
      id: signatureParameterIds[index] ?? `value${index + 1}`,
      optional: parameter.optional === true || parameter.defaultValue !== undefined,
    })),
  };
}

function localizeParameterOption(
  option: FormulaFunctionSignatureParameterOption,
  locale: SupportedFormulaLocale,
  options: FormulaFunctionResolutionOptions = {},
): LocalizedFormulaFunctionSignatureParameterOption {
  const localizedFunctionLabel = option.functionId
    ? (
      getLocalizedFunctionName(option.functionId, locale, options)
      ?? getFunctionDefinition(option.functionId, options)?.canonicalName
    )
    : null;

  return {
    value: option.value,
    label: option.label ?? localizedFunctionLabel ?? option.value,
    annotation: option.annotation,
  };
}

function localizeParameter(
  parameter: FormulaFunctionSignatureParameter,
  functionId: string,
  locale?: string,
  functionLanguage?: string,
  options: FormulaFunctionResolutionOptions = {},
): LocalizedFormulaFunctionSignatureParameter {
  const formulaLocale = resolveFormulaLocale({ locale, functionLanguage });
  const localeEntry = getFunctionLocaleEntry(functionId, formulaLocale, options);
  const localizedParameter = localeEntry?.parameters?.[parameter.id];
  const label = typeof localizedParameter === "string"
    ? localizedParameter
    : localizedParameter?.label ?? localizeGenericParameterId(parameter.id, formulaLocale);

  return {
    id: parameter.id,
    label: label ?? parameter.id,
    optional: parameter.optional ?? false,
    options: parameter.options?.map((option) => localizeParameterOption(option, formulaLocale, options)),
  };
}

export function getFunctionSignature(
  functionId: string,
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionSignature | null {
  const definition = getFunctionDefinition(functionId, options);
  return definition?.signature
    ?? synthesizeFunctionSignature(definition, options);
}

export function getLocalizedFunctionSignature(
  functionId: string,
  locale?: string,
  functionLanguage?: string,
  options: FormulaFunctionResolutionOptions = {},
): LocalizedFormulaFunctionSignature | null {
  const signatureDefinition = getFunctionSignature(functionId, options);
  if (!signatureDefinition) return null;

  return {
    functionId,
    displayName: getLocalizedFunctionName(
      functionId,
      resolveFormulaLocale({ locale, functionLanguage }),
      options,
    ) ?? getFunctionDefinition(functionId, options)?.canonicalName ?? functionId,
    parameters: signatureDefinition.parameters.map((parameter) => (
      localizeParameter(parameter, functionId, locale, functionLanguage, options)
    )),
    repeatableParameterStart: signatureDefinition.repeatableParameterStart ?? null,
  };
}

export function resolveLocalizedFunctionSignatureParameter(
  functionId: string,
  argumentIndex: number,
  locale?: string,
  functionLanguage?: string,
  options: FormulaFunctionResolutionOptions = {},
): LocalizedFormulaFunctionSignatureParameter | null {
  const signatureDefinition = getFunctionSignature(functionId, options);
  if (!signatureDefinition) return null;

  const parameter = resolveFunctionSignatureParameter(signatureDefinition, argumentIndex);
  return parameter ? localizeParameter(parameter, functionId, locale, functionLanguage, options) : null;
}

export function resolveLocalizedFunctionSignatureParameterIndex(
  functionId: string,
  argumentIndex: number,
  options: FormulaFunctionResolutionOptions = {},
): number | null {
  const signatureDefinition = getFunctionSignature(functionId, options);
  return signatureDefinition
    ? resolveFunctionSignatureParameterIndex(signatureDefinition, argumentIndex)
    : null;
}

export function formatLocalizedFunctionSignature(
  signatureDefinition: LocalizedFormulaFunctionSignature,
  argumentSeparator = ",",
): string {
  const parametersText = formatLocalizedFunctionSignatureParameterList(
    signatureDefinition,
    argumentSeparator,
  );
  return `${signatureDefinition.displayName}(${parametersText})`;
}

export function formatLocalizedFunctionSignatureParameterList(
  signatureDefinition: LocalizedFormulaFunctionSignature,
  argumentSeparator = ",",
): string {
  const repeatableStart = signatureDefinition.repeatableParameterStart;
  const separator = `${argumentSeparator} `;
  if (
    repeatableStart !== null
    && repeatableStart >= 0
    && repeatableStart < signatureDefinition.parameters.length
  ) {
    const fixedParameters = signatureDefinition.parameters.slice(0, repeatableStart);
    const repeatableParameters = signatureDefinition.parameters.slice(repeatableStart);
    const fixedText = fixedParameters.map((parameter) => parameter.label).join(separator);
    const repeatableText = repeatableParameters.map((parameter) => parameter.label).join(separator);
    const renderedRepeatable = repeatableParameters.every((parameter) => parameter.optional)
      ? `[${repeatableText}]`
      : repeatableText;
    const joined = [fixedText, renderedRepeatable].filter(Boolean).join(separator);
    return `${joined}${joined ? `${separator}...` : "..."}`;
  }

  return signatureDefinition.parameters
    .map((parameter) => (
      parameter.optional ? `[${parameter.label}]` : parameter.label
    ))
    .join(separator);
}
