import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "./runtime-msheet-adapter";
import {encodeNativeDocumentV3} from "./native-document-v3";
import {NativeWorkbookFormatError, NATIVE_WORKBOOK_MAX_FILE_BYTES, NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES, checkNativeByteLimit, encodeNativeWorkbookEnvelope} from "./native-envelope";
import {gzipNativeBytes} from "./native-compression";
export {NATIVE_WORKBOOK_MAX_FILE_BYTES, NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES} from "./native-envelope";

export const RUNTIME_NATIVE_WORKBOOK_VERSION = 3;

/** Serialize a complete, validated document using the native v3 wire format.
 * Workers receive such documents from the host's committed snapshots or strict
 * validation. The limits preserve the adapter's configured caps. */
export async function encodeRuntimeMsheetFile(validatedDocument: RuntimeWorkbookDocument, maxFileBytes = NATIVE_WORKBOOK_MAX_FILE_BYTES, maxDocumentBytes = NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES): Promise<Uint8Array> {
  checkNativeByteLimit(maxFileBytes, "file");
  const json = encodeNativeWorkbookEnvelope(encodeNativeDocumentV3(validatedDocument), RUNTIME_NATIVE_WORKBOOK_VERSION, maxDocumentBytes);
  return gzipNativeBytes(json, maxFileBytes);
}

/** Export-only entry for workers. Semantic validation is identical to import,
 * without retaining legacy migration or runtime mutation capabilities. */
export async function exportRuntimeMsheet(document: RuntimeWorkbookDocument, options: RuntimeMsheetAdapterOptions = {}) {
  const maxFileBytes = options.maxFileBytes ?? NATIVE_WORKBOOK_MAX_FILE_BYTES;
  checkNativeByteLimit(maxFileBytes, "file");
  const maxDocumentBytes = options.maxDocumentBytes ?? NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES;
  checkNativeByteLimit(maxDocumentBytes, "document");
  const validated = validateWorkbookDocument(document, {...options, resultAgreement: "strict"});
  if (validated.status !== "validated") throw new NativeWorkbookFormatError("invalid-document", validated.message);
  const bytes = await encodeRuntimeMsheetFile(validated.document, maxFileBytes, maxDocumentBytes);
  return {bytes, diagnostics: []};
}
