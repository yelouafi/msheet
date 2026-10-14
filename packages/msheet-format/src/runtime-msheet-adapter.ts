import {captureWorkbookFormulaFunctionPacks} from "@msheet/workbook-runtime";
import { validateWorkbookDocument, type WorkbookLoadOptions, type WorkbookSnapshot } from "@msheet/workbook-runtime";
import {prepareWorkbookLoad, preparedWorkbookLoadReader, type PreparedWorkbookLoad} from "@msheet/workbook-runtime";
import {createOwnedNumericBackend} from "@msheet/core/numeric";
import type { WorkbookFormatAdapter, WorkbookFormatDiagnostic } from "@msheet/workbook-io";
import { NativeWorkbookFormatError, NATIVE_WORKBOOK_EXTENSION, NATIVE_WORKBOOK_FORMAT, NATIVE_WORKBOOK_MIME_TYPE, NATIVE_WORKBOOK_MAX_FILE_BYTES, NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES, checkNativeByteLimit } from "./native-envelope";
import {encodeRuntimeMsheetReader, exportRuntimeMsheet, RUNTIME_NATIVE_WORKBOOK_VERSION} from "./export-runtime-msheet";
import {gunzipNativeBytes} from "./native-compression";
import {decodeNativeDocumentV3} from "./native-document-v3";
export {RUNTIME_NATIVE_WORKBOOK_VERSION} from "./export-runtime-msheet";

export {NativeWorkbookFormatError} from "./native-envelope";
export type {NativeWorkbookFormatErrorCode} from "./native-envelope";

export type RuntimeWorkbookDocument = ReturnType<WorkbookSnapshot["document"]>;
export interface RuntimeMsheetAdapterOptions extends WorkbookLoadOptions {
  /** Bound encoded input/output before admitting files to the host. */
  readonly maxFileBytes?: number;
  /** Bound decompressed envelope JSON on both import and export. */
  readonly maxDocumentBytes?: number;
}

/** Native v3 persists the replacement document, including retained calculation
 * inputs and authored overrides. Historical native versions are unsupported. */
export class RuntimeMsheetFormatAdapter implements WorkbookFormatAdapter<RuntimeWorkbookDocument, WorkbookFormatDiagnostic> {
  readonly format = {id: "msheet", extension: NATIVE_WORKBOOK_EXTENSION, mimeType: NATIVE_WORKBOOK_MIME_TYPE} as const;
  readonly #maxFileBytes: number;
  readonly #maxDocumentBytes: number;
  readonly #options: WorkbookLoadOptions;
  readonly #importAgreement: WorkbookLoadOptions["resultAgreement"];

  constructor(options: RuntimeMsheetAdapterOptions) {
    this.#maxFileBytes = options.maxFileBytes ?? NATIVE_WORKBOOK_MAX_FILE_BYTES;
    checkNativeByteLimit(this.#maxFileBytes, "file");
    this.#maxDocumentBytes = options.maxDocumentBytes ?? NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES;
    checkNativeByteLimit(this.#maxDocumentBytes, "document");
    // A host choice for opening only: export and validation of published state stay strict.
    this.#importAgreement = options.resultAgreement;
    this.#options = {numericBackend: options.numericBackend === undefined ? undefined : createOwnedNumericBackend(options.numericBackend),
      calculationLimits: options.calculationLimits === undefined ? undefined : {...options.calculationLimits},
      capturedFormulaFunctionPacks: options.capturedFormulaFunctionPacks ?? (options.formulaFunctionPacks === undefined ? undefined : captureWorkbookFormulaFunctionPacks(options.formulaFunctionPacks))};
  }

  #document(input: unknown): RuntimeWorkbookDocument {
    // Loading validates and owns all nested data before JSON serialization can
    // encounter caller getters or toJSON hooks. No commands/subscribers exist.
    const validated = validateWorkbookDocument(input, {...this.#options, resultAgreement: this.#importAgreement});
    if (validated.status !== "validated") {
      if (validated.code === "invalidDocument") throw new NativeWorkbookFormatError("invalid-document", validated.message);
      throw Object.assign(new Error(validated.message), {code: validated.code});
    }
    return validated.document;
  }

  async #decode(bytes: Uint8Array) {
    if (!(bytes instanceof Uint8Array)) throw new NativeWorkbookFormatError("invalid-envelope", "Expected a native workbook byte buffer.");
    if (bytes.byteLength > this.#maxFileBytes) throw new NativeWorkbookFormatError("too-large", "Native workbook exceeds the file byte limit.");
    const json = await gunzipNativeBytes(bytes, this.#maxDocumentBytes);
    let envelope: unknown;
    try {envelope = JSON.parse(new TextDecoder("utf-8", {fatal: true}).decode(json));}
    catch {throw new NativeWorkbookFormatError("invalid-json", "The workbook file is not valid UTF-8 JSON.");}
    if (!envelope || typeof envelope !== "object" || Array.isArray(envelope))
      throw new NativeWorkbookFormatError("invalid-envelope", "Expected a native workbook envelope.");
    const value = envelope as Record<string, unknown>;
    if (value.format !== NATIVE_WORKBOOK_FORMAT || !Number.isSafeInteger(value.version))
      throw new NativeWorkbookFormatError("invalid-envelope", "Invalid native workbook format or version.");
    if (value.version !== RUNTIME_NATIVE_WORKBOOK_VERSION)
      throw new NativeWorkbookFormatError("unsupported-version", "This native workbook version is not supported.");
    if (Object.keys(value).some(key => !["format", "version", "document"].includes(key)) || !("document" in value))
      throw new NativeWorkbookFormatError("invalid-envelope", "Invalid native workbook envelope fields.");
    return decodeNativeDocumentV3(value.document);
  }

  async import(bytes: Uint8Array) {
    return {document: this.#document(await this.#decode(bytes)), diagnostics: []};
  }

  /** Prepare a native open once. Adoption carries this captured environment;
   * ordinary document-based import/export retain their existing contracts. */
  async prepareImport(bytes: Uint8Array) {
    const prepared = prepareWorkbookLoad(await this.#decode(bytes), {...this.#options, resultAgreement: this.#importAgreement});
    if (prepared.status !== "prepared") {
      if (prepared.code === "invalidDocument") throw new NativeWorkbookFormatError("invalid-document", prepared.message);
      throw Object.assign(new Error(prepared.message), {code: prepared.code});
    }
    return Object.freeze({...prepared, diagnostics: [] as const});
  }

  /** Canonical serialization of a fully reconstructed load, before adoption.
   * No second semantic preparation and no retained expanded document. */
  async exportPrepared(prepared: PreparedWorkbookLoad) {
    return {bytes: await encodeRuntimeMsheetReader(preparedWorkbookLoadReader(prepared), this.#maxFileBytes, this.#maxDocumentBytes), diagnostics: []};
  }

  async export(document: RuntimeWorkbookDocument) {
    return exportRuntimeMsheet(document, {...this.#options, maxFileBytes: this.#maxFileBytes, maxDocumentBytes: this.#maxDocumentBytes});
  }
}
