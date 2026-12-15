/** Shared native envelope identity and errors, independent of document versions. */
export const NATIVE_WORKBOOK_FORMAT = "msheet";
export const NATIVE_WORKBOOK_EXTENSION = ".msheet";
export const NATIVE_WORKBOOK_MIME_TYPE = "application/vnd.msheet";
export const NATIVE_WORKBOOK_MAX_FILE_BYTES = 64 * 1024 * 1024;

export const NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES = 256 * 1024 * 1024;

export function checkNativeByteLimit(limit: number, kind: "file" | "document"): void {
  if (!Number.isSafeInteger(limit) || limit < 1) throw new TypeError(`Expected a positive native ${kind} byte limit.`);
}

/** Envelope serialization only. Callers own document-version validation. */
export function encodeNativeWorkbookEnvelope(document: unknown, version: number, maxDocumentBytes = NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES) {
  checkNativeByteLimit(maxDocumentBytes, "document");
  if (!Number.isSafeInteger(version) || version < 1) throw new TypeError("Expected a positive native workbook version.");
  const bytes = new TextEncoder().encode(JSON.stringify({format: NATIVE_WORKBOOK_FORMAT, version, document}));
  if (bytes.byteLength > maxDocumentBytes) throw new NativeWorkbookFormatError("too-large", "Native workbook exceeds the document byte limit.");
  return bytes;
}

export type NativeWorkbookFormatErrorCode =
  | "invalid-compression"
  | "too-large"
  | "invalid-json"
  | "invalid-envelope"
  | "invalid-document"
  | "unsupported-version";

export class NativeWorkbookFormatError extends Error {
  constructor(
    public readonly code: NativeWorkbookFormatErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "NativeWorkbookFormatError";
  }
}
