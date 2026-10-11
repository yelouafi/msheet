import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "./runtime-msheet-adapter";
import {encodeNativeDocumentV3} from "./native-document-v3";
import {NativeWorkbookFormatError, NATIVE_WORKBOOK_MAX_FILE_BYTES, encodeNativeWorkbookEnvelope} from "./native-envelope";
export {NATIVE_WORKBOOK_MAX_FILE_BYTES} from "./native-envelope";

export const RUNTIME_NATIVE_WORKBOOK_VERSION = 3;

/** Serialize a complete, validated document using the native v3 wire format.
 * Workers receive such documents from the host's committed snapshots or strict
 * validation. The optional limit preserves the adapter's configured file cap. */
export function encodeRuntimeMsheetFile(validatedDocument: RuntimeWorkbookDocument, maxFileBytes = NATIVE_WORKBOOK_MAX_FILE_BYTES): Uint8Array {
  return encodeNativeWorkbookEnvelope(encodeNativeDocumentV3(validatedDocument), RUNTIME_NATIVE_WORKBOOK_VERSION, maxFileBytes);
}

/** Export-only entry for workers. Semantic validation is identical to import,
 * without retaining legacy migration or runtime mutation capabilities. */
export function exportRuntimeMsheet(document: RuntimeWorkbookDocument, options: RuntimeMsheetAdapterOptions = {}) {
  const maxFileBytes = options.maxFileBytes ?? NATIVE_WORKBOOK_MAX_FILE_BYTES;
  if (!Number.isSafeInteger(maxFileBytes) || maxFileBytes < 1) throw new TypeError("Expected a positive native file byte limit.");
  const validated = validateWorkbookDocument(document, {...options, resultAgreement: "strict"});
  if (validated.status !== "validated") throw new NativeWorkbookFormatError("invalid-document", validated.message);
  const bytes = encodeRuntimeMsheetFile(validated.document, maxFileBytes);
  return {bytes, diagnostics: []};
}
