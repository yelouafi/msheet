/** Shared native envelope identity and errors, independent of document versions. */
export const NATIVE_WORKBOOK_FORMAT = "msheet";
export const NATIVE_WORKBOOK_EXTENSION = ".msheet";
export const NATIVE_WORKBOOK_MIME_TYPE = "application/vnd.msheet+json";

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

