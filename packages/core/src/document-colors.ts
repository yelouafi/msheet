export const MAX_DOCUMENT_CUSTOM_COLORS = 18;

export {normalizeRgb as normalizeDocumentColor} from "@msheet/color";
import {normalizeRgb as normalizeDocumentColor} from "@msheet/color";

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
