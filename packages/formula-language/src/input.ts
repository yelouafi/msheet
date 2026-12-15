import type { FormulaDialectOptions } from "@msheet/formula/dialect";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import type { FormulaFunctionResolutionOptions } from "./function-registry";
import { getLocalizedFunctionName, resolveFunctionDefinition } from "./functions";
import { resolveFormulaLocale } from "@msheet/formula/formula-locale";
import {
  getCanonicalBooleanLiteral,
  getLocalizedBooleanLiteral,
  resolveBooleanLiteral,
} from "@msheet/formula/localization";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";

export interface FormulaInputParts {
  prefix: "=" | "+";
  prefixIndex: number;
  expression: string;
}

export function getFormulaInputParts(input: string): FormulaInputParts | null {
  const prefixIndex = input.search(/\S/);
  if (prefixIndex < 0) return null;

  const prefix = input[prefixIndex];
  if (prefix !== "=" && prefix !== "+") return null;

  return {
    prefix,
    prefixIndex,
    expression: input.slice(prefixIndex + 1),
  };
}

export function getFormulaExpression(input: string): string | null {
  return getFormulaInputParts(input)?.expression ?? null;
}

export function isFormulaInput(input: string): boolean {
  return getFormulaInputParts(input) !== null;
}

export function normalizeFormulaInput(input: string): string {
  const parts = getFormulaInputParts(input);
  if (!parts || parts.prefix === "=") return input;

  return `${input.slice(0, parts.prefixIndex)}=${input.slice(parts.prefixIndex + 1)}`;
}

export function canonicalizeFormulaInput(
  input: string,
  dialectOptions: FormulaDialectOptions & FormulaFunctionResolutionOptions = {},
): string {
  const normalized = normalizeFormulaInput(input);
  const parts = getFormulaInputParts(normalized);
  if (!parts) return normalized;

  let tokens;
  try {
    tokens = tokenize(parts.expression, dialectOptions);
  } catch {
    return normalized;
  }

  const prefix = normalized.slice(0, parts.prefixIndex + 1);
  const body = parts.expression;
  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    if (token.type === TokenType.EOF) break;

    const sourceLength = token.sourceLength ?? token.value.length;
    result += body.slice(cursor, token.position);
    let replacement = body.slice(token.position, token.position + sourceLength);

    if (token.type === TokenType.Number) {
      replacement = token.value;
    } else if (token.type === TokenType.Boolean) {
      const value = resolveBooleanLiteral(token.value);
      if (value !== null) {
        replacement = getCanonicalBooleanLiteral(value);
      }
    } else if (token.type === TokenType.Identifier && tokens[i + 1]?.type === TokenType.LParen) {
      const definition = resolveFunctionDefinition(token.value, dialectOptions);
      if (definition) {
        replacement = definition.canonicalName;
      }
    } else if (token.type === TokenType.Comma) {
      replacement = ",";
    }

    changed ||= replacement !== body.slice(token.position, token.position + sourceLength);
    result += replacement;
    cursor = token.position + sourceLength;
  }

  result += body.slice(cursor);
  return changed ? `${prefix}${result}` : normalized;
}

export function localizeFormulaInput(
  input: string,
  dialectOptions: FormulaDialectOptions & FormulaFunctionResolutionOptions = {},
): string {
  const normalized = normalizeFormulaInput(input);
  const parts = getFormulaInputParts(normalized);
  if (!parts) return normalized;

  let tokens;
  try {
    tokens = tokenize(parts.expression, { decimalSeparator: "." });
  } catch {
    return normalized;
  }

  const prefix = normalized.slice(0, parts.prefixIndex + 1);
  const body = parts.expression;
  const formulaLocale = resolveFormulaLocale(dialectOptions);
  const dialect = resolveFormulaDialect(dialectOptions);
  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i];
    if (token.type === TokenType.EOF) break;

    const sourceLength = token.sourceLength ?? token.value.length;
    result += body.slice(cursor, token.position);
    let replacement = body.slice(token.position, token.position + sourceLength);

    if (token.type === TokenType.Number) {
      replacement = dialect.decimalSeparator === ","
        ? token.value.replace(".", ",")
        : token.value;
    } else if (token.type === TokenType.Boolean) {
      const value = resolveBooleanLiteral(token.value);
      if (value !== null) {
        replacement = getLocalizedBooleanLiteral(value, formulaLocale);
      }
    } else if (token.type === TokenType.Identifier && tokens[i + 1]?.type === TokenType.LParen) {
      const definition = resolveFunctionDefinition(token.value, dialectOptions);
      if (definition) {
        replacement = getLocalizedFunctionName(
          definition.id,
          formulaLocale,
          dialectOptions,
        ) ?? definition.canonicalName;
      }
    } else if (token.type === TokenType.Comma) {
      replacement = dialect.argumentSeparator;
    }

    changed ||= replacement !== body.slice(token.position, token.position + sourceLength);
    result += replacement;
    cursor = token.position + sourceLength;
  }

  result += body.slice(cursor);
  return changed ? `${prefix}${result}` : normalized;
}
