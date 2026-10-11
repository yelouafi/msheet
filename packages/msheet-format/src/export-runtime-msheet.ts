import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "./runtime-msheet-adapter";
import {NativeWorkbookFormatError, encodeNativeWorkbookEnvelope} from "./native-envelope";
export {encodeNativeWorkbookEnvelope} from "./native-envelope";

export const RUNTIME_NATIVE_WORKBOOK_VERSION = 2;

/** Export-only entry for workers. Semantic validation is identical to import,
 * without retaining legacy migration or runtime mutation capabilities. */
export function exportRuntimeMsheet(document: RuntimeWorkbookDocument, options: RuntimeMsheetAdapterOptions = {}) {
  const maxFileBytes = options.maxFileBytes ?? 64 * 1024 * 1024;
  if (!Number.isSafeInteger(maxFileBytes) || maxFileBytes < 1) throw new TypeError("Expected a positive native file byte limit.");
  const validated = validateWorkbookDocument(document, {...options, acceptRecordedResourceErrors: true});
  if (validated.status !== "validated") throw new NativeWorkbookFormatError("invalid-document", validated.message);
  const bytes = encodeNativeWorkbookEnvelope(validated.document, RUNTIME_NATIVE_WORKBOOK_VERSION, maxFileBytes);
  return {bytes, diagnostics: []};
}
