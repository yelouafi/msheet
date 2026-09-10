import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "./runtime-msheet-adapter";
import {NativeWorkbookFormatError, NATIVE_WORKBOOK_FORMAT} from "./native-envelope";

export const RUNTIME_NATIVE_WORKBOOK_VERSION = 2;

/** Export-only entry for workers. Semantic validation is identical to import,
 * without retaining legacy migration or runtime mutation capabilities. */
export function exportRuntimeMsheet(document: RuntimeWorkbookDocument, options: RuntimeMsheetAdapterOptions = {}) {
  const maxFileBytes = options.maxFileBytes ?? 64 * 1024 * 1024;
  if (!Number.isSafeInteger(maxFileBytes) || maxFileBytes < 1) throw new TypeError("Expected a positive native file byte limit.");
  const validated = validateWorkbookDocument(document, options);
  if (validated.status !== "validated") throw new NativeWorkbookFormatError("invalid-document", validated.message);
  const bytes = new TextEncoder().encode(JSON.stringify({format: NATIVE_WORKBOOK_FORMAT, version: RUNTIME_NATIVE_WORKBOOK_VERSION, document: validated.document}));
  if (bytes.byteLength > maxFileBytes) throw new NativeWorkbookFormatError("invalid-envelope", "Native workbook exceeds the file byte limit.");
  return {bytes, diagnostics: []};
}
