import {tokenizeXml as tokenizeOoxmlXml, type XmlToken} from "@msheet/ooxml";

// Several feature readers scan the same part. Keep diagnostics by the original
// bytes so the workbook reader reports replacements once per part, not per scan.
// Weak keys do not retain packages after import, including failed imports.
const replacementCounts = new WeakMap<Uint8Array, number>();

export function* tokenizeXml(bytes: Uint8Array): Iterable<XmlToken> {
  let count = 0;
  for (const token of tokenizeOoxmlXml(bytes, undefined, {
    replaceForbiddenCharacters: true,
    onForbiddenCharacterReplacement: () => {count += 1;},
  })) yield token;
  replacementCounts.set(bytes, count);
}

export function forbiddenCharacterReplacementCount(bytes: Uint8Array): number {
  return replacementCounts.get(bytes) ?? 0;
}
