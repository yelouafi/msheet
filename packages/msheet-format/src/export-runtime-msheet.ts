import {isCommittedWorkbookDocument, validateWorkbookDocumentReader} from "@msheet/workbook-runtime/validation";
import type {WorkbookDocumentReader} from "@msheet/workbook-runtime";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "./runtime-msheet-adapter";
import {encodeNativeDocumentV4, encodeNativeDocumentReader} from "./native-document-v4";
import {NativeWorkbookFormatError, NATIVE_WORKBOOK_MAX_FILE_BYTES, NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES, checkNativeByteLimit, encodeNativeWorkbookEnvelope} from "./native-envelope";
import {gzipNativeBytes} from "./native-compression";
export {NATIVE_WORKBOOK_MAX_FILE_BYTES, NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES} from "./native-envelope";

export const RUNTIME_NATIVE_WORKBOOK_VERSION = 4;

/** Serialize a complete, validated document using the native v4 wire format.
 * Workers receive such documents from the host's committed snapshots or strict
 * validation. The limits preserve the adapter's configured caps. */
export async function encodeRuntimeMsheetFile(document: RuntimeWorkbookDocument, maxFileBytes = NATIVE_WORKBOOK_MAX_FILE_BYTES, maxDocumentBytes = NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES): Promise<Uint8Array> {
  return encodeFile(document, encodeNativeDocumentV4, maxFileBytes, maxDocumentBytes);
}

/** Same transport for a complete, version-pinned runtime record reader. */
export async function encodeRuntimeMsheetReader(reader: WorkbookDocumentReader, maxFileBytes = NATIVE_WORKBOOK_MAX_FILE_BYTES, maxDocumentBytes = NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES): Promise<Uint8Array> {
  return encodeFile(reader, encodeNativeDocumentReader, maxFileBytes, maxDocumentBytes);
}

async function encodeFile<T>(input: T, encode: (input: T) => unknown, maxFileBytes: number, maxDocumentBytes: number): Promise<Uint8Array> {
  checkNativeByteLimit(maxFileBytes, "file");
  checkNativeByteLimit(maxDocumentBytes, "document");
  const json = encodeNativeWorkbookEnvelope(encode(input), RUNTIME_NATIVE_WORKBOOK_VERSION, maxDocumentBytes);
  return gzipNativeBytes(json, maxFileBytes);
}

/** Export-only entry for workers. Semantic validation is identical to import,
 * without retaining legacy migration or runtime mutation capabilities. */
export async function exportRuntimeMsheet(document: RuntimeWorkbookDocument, options: RuntimeMsheetAdapterOptions = {}) {
  const maxFileBytes = options.maxFileBytes ?? NATIVE_WORKBOOK_MAX_FILE_BYTES;
  checkNativeByteLimit(maxFileBytes, "file");
  const maxDocumentBytes = options.maxDocumentBytes ?? NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES;
  checkNativeByteLimit(maxDocumentBytes, "document");
  if (isCommittedWorkbookDocument(document)) return {bytes: await encodeRuntimeMsheetFile(document, maxFileBytes, maxDocumentBytes), diagnostics: []};
  const validated = validateWorkbookDocumentReader(document, {...options, resultAgreement: "strict"});
  if (validated.status !== "validated") throw new NativeWorkbookFormatError("invalid-document", validated.message);
  const bytes = await encodeRuntimeMsheetReader(validated.document, maxFileBytes, maxDocumentBytes);
  return {bytes, diagnostics: []};
}
