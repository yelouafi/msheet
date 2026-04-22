import type {
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameter,
} from "./function-definition";
import { getFunctionLocaleEntry } from "./function-locale-registry";
import { resolveFormulaLocale } from "./formula-locale";
import {
  getCoreFunctionSignature,
  resolveFunctionSignatureParameter,
  resolveFunctionSignatureParameterIndex,
} from "./function-signature-registry";
import { getFunctionDefinition, getLocalizedFunctionName } from "./functions";

export interface LocalizedFormulaFunctionSignatureParameter {
  id: string;
  label: string;
  optional: boolean;
}

export interface LocalizedFormulaFunctionSignature {
  functionId: string;
  displayName: string;
  parameters: readonly LocalizedFormulaFunctionSignatureParameter[];
  repeatableParameterStart: number | null;
}

function localizeParameter(
  parameter: FormulaFunctionSignatureParameter,
  functionId: string,
  locale?: string,
  functionLanguage?: string,
): LocalizedFormulaFunctionSignatureParameter {
  const formulaLocale = resolveFormulaLocale({ locale, functionLanguage });
  const localeEntry = getFunctionLocaleEntry(functionId, formulaLocale);
  const localizedParameter = localeEntry?.parameters?.[parameter.id];
  const label = typeof localizedParameter === "string"
    ? localizedParameter
    : localizedParameter?.label;

  return {
    id: parameter.id,
    label: label ?? parameter.id,
    optional: parameter.optional ?? false,
  };
}

export function getFunctionSignature(
  functionId: string,
): FormulaFunctionSignature | null {
  const definition = getFunctionDefinition(functionId);
  return definition?.signature ?? getCoreFunctionSignature(functionId);
}

export function getLocalizedFunctionSignature(
  functionId: string,
  locale?: string,
  functionLanguage?: string,
): LocalizedFormulaFunctionSignature | null {
  const signatureDefinition = getFunctionSignature(functionId);
  if (!signatureDefinition) return null;

  return {
    functionId,
    displayName: getLocalizedFunctionName(
      functionId,
      resolveFormulaLocale({ locale, functionLanguage }),
    ) ?? getFunctionDefinition(functionId)?.canonicalName ?? functionId,
    parameters: signatureDefinition.parameters.map((parameter) => (
      localizeParameter(parameter, functionId, locale, functionLanguage)
    )),
    repeatableParameterStart: signatureDefinition.repeatableParameterStart ?? null,
  };
}

export function resolveLocalizedFunctionSignatureParameter(
  functionId: string,
  argumentIndex: number,
  locale?: string,
  functionLanguage?: string,
): LocalizedFormulaFunctionSignatureParameter | null {
  const signatureDefinition = getFunctionSignature(functionId);
  if (!signatureDefinition) return null;

  const parameter = resolveFunctionSignatureParameter(signatureDefinition, argumentIndex);
  return parameter ? localizeParameter(parameter, functionId, locale, functionLanguage) : null;
}

export function resolveLocalizedFunctionSignatureParameterIndex(
  functionId: string,
  argumentIndex: number,
): number | null {
  const signatureDefinition = getFunctionSignature(functionId);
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
