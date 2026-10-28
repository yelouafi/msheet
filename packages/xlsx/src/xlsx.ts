import {
  OoxmlArchiveError,
  OoxmlPackageError,
  OoxmlXmlError,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import { decodeXlsxCoreWorkbook } from "./spreadsheetml-reader";
import { encodeXlsxCoreWorkbook } from "./spreadsheetml-writer";
import type {
  DecodedXlsxCoreWorkbook,
  XlsxCoreWorkbookRecord,
} from "./xlsx-core-records";
import { XlsxWorkbookFormatError, type XlsxWarning } from "./xlsx-workbook";

export type XlsxWorkbook = XlsxCoreWorkbookRecord;
export type DecodedXlsxWorkbook = DecodedXlsxCoreWorkbook;

const XML_RESOURCE_LIMIT_CODES = new Set<OoxmlXmlError["code"]>([
  "xml-too-large",
  "xml-too-deep",
  "too-many-attributes",
  "too-many-tokens",
]);

function isResourceLimitError(cause: OoxmlArchiveError | OoxmlXmlError): boolean {
  return cause instanceof OoxmlArchiveError
    ? cause.code === "file-too-large" || cause.code === "too-many-entries"
    : XML_RESOURCE_LIMIT_CODES.has(cause.code);
}

function mapFormatError(cause: unknown): XlsxWorkbookFormatError {
  if (cause instanceof XlsxWorkbookFormatError) return cause;
  if (
    cause instanceof OoxmlArchiveError
    || cause instanceof OoxmlPackageError
    || cause instanceof OoxmlXmlError
  ) {
    return new XlsxWorkbookFormatError(
      (cause instanceof OoxmlArchiveError || cause instanceof OoxmlXmlError)
        && isResourceLimitError(cause)
        ? "file-too-large"
        : "invalid-file",
      cause.message,
    );
  }
  return new XlsxWorkbookFormatError("invalid-file", "The XLSX workbook could not be read.");
}

/** Reads an XLSX archive into the format-native, application-independent model. */
export async function readXlsx(
  input: ArrayBuffer | Uint8Array,
): Promise<DecodedXlsxWorkbook> {
  try {
    return decodeXlsxCoreWorkbook(await readOoxmlArchive(input));
  } catch (cause) {
    throw mapFormatError(cause);
  }
}

/** Writes the format-native model as an XLSX archive. */
export async function writeXlsx(workbook: XlsxWorkbook, onWarning?: (warning: XlsxWarning) => void): Promise<Uint8Array> {
  try {
    return await writeOoxmlArchive(encodeXlsxCoreWorkbook(workbook, onWarning));
  } catch (cause) {
    throw mapFormatError(cause);
  }
}
