export const MAX_DOCUMENT_CUSTOM_COLORS = 18;

const SHORT_HEX_COLOR_RE = /^#([\da-f]{3})$/i;
const FULL_HEX_COLOR_RE = /^#([\da-f]{6})$/i;

export function normalizeDocumentColor(value: string | null | undefined): string | undefined {
  if (typeof value !== "string") return undefined;
  const trimmed = value.trim();
  if (trimmed === "") return undefined;

  const shortMatch = trimmed.match(SHORT_HEX_COLOR_RE);
  if (shortMatch) {
    const [r, g, b] = shortMatch[1].split("");
    return `#${r}${r}${g}${g}${b}${b}`.toLowerCase();
  }

  const fullMatch = trimmed.match(FULL_HEX_COLOR_RE);
  if (!fullMatch) return undefined;
  return `#${fullMatch[1]}`.toLowerCase();
}

export function normalizeDocumentCustomColors(
  colors: Iterable<string> | null | undefined,
): string[] {
  const normalized: string[] = [];
  if (!colors) return normalized;

  for (const color of colors) {
    const next = normalizeDocumentColor(color);
    if (!next || normalized.includes(next)) continue;
    normalized.push(next);
    if (normalized.length >= MAX_DOCUMENT_CUSTOM_COLORS) break;
  }

  return normalized;
}

export function rememberDocumentCustomColor(
  colors: Iterable<string> | null | undefined,
  color: string,
): string[] {
  const nextColor = normalizeDocumentColor(color);
  if (!nextColor) return normalizeDocumentCustomColors(colors);

  return [
    nextColor,
    ...normalizeDocumentCustomColors(colors).filter((value) => value !== nextColor),
  ].slice(0, MAX_DOCUMENT_CUSTOM_COLORS);
}
