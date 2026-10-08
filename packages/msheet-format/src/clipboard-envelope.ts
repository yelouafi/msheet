/** Versioned browser clipboard envelope, outside workbook/session. */
export const WORKBOOK_DOCUMENT_CLIPBOARD_MIME = "application/x-msheet-ranges+json";
const MAX_LENGTH = 8_000_000;
export function encodeWorkbookClipboardDocument(documents: unknown, text: string): string | null {
  if (!Array.isArray(documents) || !documents.length) return null;
  const encoded = JSON.stringify({version: 1, text, documents});
  return encoded.length <= MAX_LENGTH ? encoded : null;
}
export function decodeWorkbookClipboardDocument(encoded: string, text: string): unknown | null {
  if (!encoded || encoded.length > MAX_LENGTH) return null;
  try {
    const input = JSON.parse(encoded);
    if (!input || typeof input !== "object" || Array.isArray(input) || input.version !== 1 || input.text !== text
      || Object.keys(input).some(key => !["version", "text", "documents"].includes(key)) || !Array.isArray(input.documents)) return null;
    return input.documents;
  } catch {return null;}
}
