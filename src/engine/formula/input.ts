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
