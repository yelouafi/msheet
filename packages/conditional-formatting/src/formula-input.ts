export function normalizeFormulaInput(input: string): string {
  const trimmed = input.trim();
  if (trimmed.startsWith("+")) return `=${trimmed.slice(1)}`;
  return trimmed;
}

export function getFormulaExpression(input: string): string | null {
  const normalized = normalizeFormulaInput(input);
  if (!normalized.startsWith("=")) return null;
  return normalized.slice(1);
}
