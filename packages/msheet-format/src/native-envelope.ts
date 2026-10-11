/** Shared native envelope identity and errors, independent of document versions. */
export const NATIVE_WORKBOOK_FORMAT = "msheet";
export const NATIVE_WORKBOOK_EXTENSION = ".msheet";
export const NATIVE_WORKBOOK_MIME_TYPE = "application/vnd.msheet+json";
export const NATIVE_WORKBOOK_MAX_FILE_BYTES = 64 * 1024 * 1024;

/** Envelope serialization only. Callers own document-version validation. */
export function encodeNativeWorkbookEnvelope(document: unknown, version: number, maxFileBytes = NATIVE_WORKBOOK_MAX_FILE_BYTES) {
  if (!Number.isSafeInteger(maxFileBytes) || maxFileBytes < 1) throw new TypeError("Expected a positive native file byte limit.");
  if (!Number.isSafeInteger(version) || version < 1) throw new TypeError("Expected a positive native workbook version.");
  const bytes = new TextEncoder().encode(JSON.stringify({format: NATIVE_WORKBOOK_FORMAT, version, document}));
  if (bytes.byteLength > maxFileBytes) throw new NativeWorkbookFormatError("invalid-envelope", "Native workbook exceeds the file byte limit.");
  return bytes;
}

export type NativeWorkbookFormatErrorCode =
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
