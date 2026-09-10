import { validateWorkbookDocument, type WorkbookLoadOptions, type WorkbookSnapshot } from "@msheet/workbook-runtime";
import {createOwnedNumericBackend} from "@msheet/core/numeric";
import type { WorkbookFormatAdapter, WorkbookFormatDiagnostic } from "@msheet/workbook-io";
import { NativeWorkbookFormatError, NATIVE_WORKBOOK_EXTENSION, NATIVE_WORKBOOK_FORMAT, NATIVE_WORKBOOK_MIME_TYPE } from "./native-envelope";
import {exportRuntimeMsheet, RUNTIME_NATIVE_WORKBOOK_VERSION} from "./export-runtime-msheet";
export {RUNTIME_NATIVE_WORKBOOK_VERSION} from "./export-runtime-msheet";

export {NativeWorkbookFormatError} from "./native-envelope";
export type {NativeWorkbookFormatErrorCode} from "./native-envelope";

export type RuntimeWorkbookDocument = ReturnType<WorkbookSnapshot["document"]>;
export interface RuntimeMsheetAdapterOptions extends WorkbookLoadOptions {
  /** Bound encoded input/output before admitting files to the host. */
  readonly maxFileBytes?: number;
}

/** Native v2 persists the replacement document, including retained calculation
 * inputs and authored overrides. Version 0/1 migration is a separate explicit
 * adapter responsibility; neither engine is used as a compatibility wrapper. */
export class RuntimeMsheetFormatAdapter implements WorkbookFormatAdapter<RuntimeWorkbookDocument, WorkbookFormatDiagnostic> {
  readonly format = {id: "msheet", extension: NATIVE_WORKBOOK_EXTENSION, mimeType: NATIVE_WORKBOOK_MIME_TYPE} as const;
  readonly #maxFileBytes: number;
  readonly #options: WorkbookLoadOptions;

  constructor(options: RuntimeMsheetAdapterOptions) {
    this.#maxFileBytes = options.maxFileBytes ?? 64 * 1024 * 1024;
    if (!Number.isSafeInteger(this.#maxFileBytes) || this.#maxFileBytes < 1) throw new TypeError("Expected a positive native file byte limit.");
    this.#options = {numericBackend: options.numericBackend === undefined ? undefined : createOwnedNumericBackend(options.numericBackend),
      calculationLimits: options.calculationLimits === undefined ? undefined : {...options.calculationLimits},
      formulaFunctionPacks: options.formulaFunctionPacks === undefined ? undefined : [...options.formulaFunctionPacks]};
  }

  #document(input: unknown): RuntimeWorkbookDocument {
    // Loading validates and owns all nested data before JSON serialization can
    // encounter caller getters or toJSON hooks. No commands/subscribers exist.
    const validated = validateWorkbookDocument(input, this.#options);
    if (validated.status !== "validated") throw new NativeWorkbookFormatError("invalid-document", validated.message);
    return validated.document;
  }

  async import(bytes: Uint8Array) {
    if (!(bytes instanceof Uint8Array) || bytes.byteLength > this.#maxFileBytes)
      throw new NativeWorkbookFormatError("invalid-envelope", "Native workbook exceeds the file byte limit or is not a byte buffer.");
    let envelope: unknown;
    try {envelope = JSON.parse(new TextDecoder("utf-8", {fatal: true}).decode(bytes));}
    catch {throw new NativeWorkbookFormatError("invalid-json", "The workbook file is not valid UTF-8 JSON.");}
    if (!envelope || typeof envelope !== "object" || Array.isArray(envelope))
      throw new NativeWorkbookFormatError("invalid-envelope", "Expected a native workbook envelope.");
    const value = envelope as Record<string, unknown>;
    if (value.format !== NATIVE_WORKBOOK_FORMAT || !Number.isSafeInteger(value.version))
      throw new NativeWorkbookFormatError("invalid-envelope", "Invalid native workbook format or version.");
    if (value.version === 0 || value.version === 1) {
      const field = value.version === 0 ? "workbook" : "document";
      if (Object.keys(value).some(key => !["format", "version", field].includes(key)) || !Object.hasOwn(value, field))
        throw new NativeWorkbookFormatError("invalid-envelope", "Invalid legacy native workbook envelope fields.");
      const {migrateLegacyNativeDocument} = await import("./migrate-legacy-native");
      const document = migrateLegacyNativeDocument(value[field], this.#options, this.#options.calculationLimits?.maxMaterializedCells ?? this.#maxFileBytes);
      return {document, diagnostics: [{severity: "warning" as const, code: "legacy-native-migrated",
        message: "The legacy workbook was migrated. Formulas and Pivot reports were recalculated because the file did not retain their evaluation inputs and report captures."}]};
    }
    if (value.version !== RUNTIME_NATIVE_WORKBOOK_VERSION)
      throw new NativeWorkbookFormatError("unsupported-version", "This native workbook version is not supported.");
    if (Object.keys(value).some(key => !["format", "version", "document"].includes(key)) || !("document" in value))
      throw new NativeWorkbookFormatError("invalid-envelope", "Invalid native workbook envelope fields.");
    return {document: this.#document(value.document), diagnostics: []};
  }

  async export(document: RuntimeWorkbookDocument) {
    return exportRuntimeMsheet(document, {...this.#options, maxFileBytes: this.#maxFileBytes});
  }
}
