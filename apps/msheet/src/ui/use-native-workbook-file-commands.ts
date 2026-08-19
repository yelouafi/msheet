import {
  useCallback,
  useMemo,
  useRef,
  type ChangeEvent,
  type RefObject,
} from "react";
import {
  NativeWorkbookFormatError,
  NATIVE_WORKBOOK_EXTENSION,
  NATIVE_WORKBOOK_MIME_TYPE,
  parseNativeWorkbook,
  parseXlsxWorkbook,
  XlsxWorkbookFormatError,
  XLSX_WORKBOOK_EXTENSION,
  XLSX_WORKBOOK_MIME_TYPE,
  type NativeWorkbookFormatErrorCode,
  type XlsxCompatibilityWarning,
  type XlsxWorkbookFormatErrorCode,
} from "./spreadsheet-ui-session";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";
import {
  createNewSpreadsheetStoreDocument,
  replaceSpreadsheetStoreDocument,
} from "../store/spreadsheet-store";
import {
  getWorkbookIdentity,
  resetWorkbookIdentity,
  setOpenedWorkbookIdentity,
} from "../workbook-identity";
import { publishUiFeedback } from "../ui-feedback";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

export interface NativeWorkbookFileCommands {
  createNewWorkbook: () => void;
  fileInputRef: RefObject<HTMLInputElement | null>;
  handleFileInputChange: (event: ChangeEvent<HTMLInputElement>) => void;
  exportXlsx: () => void;
  openFilePicker: () => void;
  saveCopy: () => void;
}

const OPEN_ERROR_KEYS = {
  "invalid-document": "file.openError.invalidDocument",
  "invalid-envelope": "file.openError.invalidEnvelope",
  "invalid-json": "file.openError.invalidJson",
  "unsupported-version": "file.openError.unsupportedVersion",
} as const satisfies Record<NativeWorkbookFormatErrorCode, UiMessageKey>;

const XLSX_OPEN_ERROR_KEYS = {
  "empty-workbook": "file.xlsx.openError.emptyWorkbook",
  "file-too-large": "file.xlsx.openError.fileTooLarge",
  "invalid-file": "file.xlsx.openError.invalidFile",
} as const satisfies Record<XlsxWorkbookFormatErrorCode, UiMessageKey>;

function sanitizeDownloadFileName(name: string): string {
  const sanitized = name
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_")
    .trim()
    .replace(/\.+$/g, "");
  return sanitized || "Untitled spreadsheet";
}

function getDownloadBaseName(): string {
  const identity = getWorkbookIdentity();
  return identity.name
    ?? identity.fileName?.replace(/\.(msheet|xlsx)$/i, "")
    ?? "Untitled spreadsheet";
}

function getDownloadFileName(extension: string): string {
  return `${sanitizeDownloadFileName(getDownloadBaseName())}${extension}`;
}

function downloadNativeWorkbook(fileName: string, text: string): void {
  const url = URL.createObjectURL(new Blob([text], { type: NATIVE_WORKBOOK_MIME_TYPE }));
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.style.display = "none";
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function downloadXlsxWorkbook(fileName: string, bytes: Uint8Array): void {
  const blobBytes = bytes.slice().buffer;
  const url = URL.createObjectURL(new Blob([blobBytes], { type: XLSX_WORKBOOK_MIME_TYPE }));
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.style.display = "none";
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function isXlsxFile(file: File): boolean {
  return file.name.toLowerCase().endsWith(XLSX_WORKBOOK_EXTENSION)
    || file.type === XLSX_WORKBOOK_MIME_TYPE;
}

function getWarningDetail(
  fileName: string,
  warnings: readonly XlsxCompatibilityWarning[],
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  return t("file.xlsx.compatibilityWarningDetail", {
    count: warnings.length,
    name: fileName,
  });
}

function getWarningDetails(
  warnings: readonly XlsxCompatibilityWarning[],
): readonly string[] {
  return warnings.map((warning) => warning.sheetName
    ? `${warning.sheetName}: ${warning.message}`
    : warning.message);
}

export function useNativeWorkbookFileCommands(): NativeWorkbookFileCommands {
  const { t } = useUiStrings();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const openRequestIdRef = useRef(0);

  const handleFileInputChange = useCallback((event: ChangeEvent<HTMLInputElement>) => {
    const file = event.currentTarget.files?.[0] ?? null;
    event.currentTarget.value = "";
    if (!file) return;

    const requestId = ++openRequestIdRef.current;
    const xlsx = isXlsxFile(file);
    const parsed = xlsx
      ? file.arrayBuffer().then((bytes) => parseXlsxWorkbook(bytes))
      : file.text().then((text) => parseNativeWorkbook(text));
    parsed
      .then((result) => {
        if (requestId !== openRequestIdRef.current) return;
        replaceSpreadsheetStoreDocument(result.state);
        setOpenedWorkbookIdentity(file.name);
        const warnings = "warnings" in result ? result.warnings : [];
        publishUiFeedback(xlsx
          ? warnings.length > 0
            ? {
                code: "xlsxOpenedWithWarnings",
                detail: getWarningDetail(file.name, warnings, t),
                details: getWarningDetails(warnings),
              }
            : { code: "xlsxOpened", detail: file.name }
          : { code: "nativeOpened", detail: file.name });
      })
      .catch((error: unknown) => {
        if (requestId !== openRequestIdRef.current) return;
        if (xlsx) {
          const detail = error instanceof XlsxWorkbookFormatError
            ? t(XLSX_OPEN_ERROR_KEYS[error.code])
            : t("file.xlsx.openError.generic");
          publishUiFeedback({ code: "xlsxOpenFailed", detail });
          return;
        }
        const detail = error instanceof NativeWorkbookFormatError
          ? t(OPEN_ERROR_KEYS[error.code])
          : t("file.openError.generic");
        publishUiFeedback({ code: "nativeOpenFailed", detail });
      });
  }, [t]);

  const openFilePicker = useCallback(() => {
    fileInputRef.current?.click();
  }, []);

  const createNewWorkbook = useCallback(() => {
    openRequestIdRef.current += 1;
    createNewSpreadsheetStoreDocument();
    resetWorkbookIdentity();
    publishUiFeedback({ code: "workbookCreated" });
  }, []);

  const saveCopy = useCallback(() => {
    const exported = getSpreadsheetSessionRuntimeBinding().session.nativeWorkbook.createExport();
    const fileName = getDownloadFileName(NATIVE_WORKBOOK_EXTENSION);
    downloadNativeWorkbook(fileName, exported.text);
    publishUiFeedback({ code: "nativeSaved", detail: fileName });
  }, []);

  const exportXlsx = useCallback(() => {
    getSpreadsheetSessionRuntimeBinding().session.xlsxWorkbook.createExport()
      .then((exported) => {
        const fileName = getDownloadFileName(exported.extension);
        downloadXlsxWorkbook(fileName, exported.bytes);
        publishUiFeedback(exported.warnings.length > 0
          ? {
              code: "xlsxSavedWithWarnings",
              detail: getWarningDetail(fileName, exported.warnings, t),
              details: getWarningDetails(exported.warnings),
            }
          : { code: "xlsxSaved", detail: fileName });
      })
      .catch(() => {
        publishUiFeedback({ code: "xlsxExportFailed" });
      });
  }, [t]);

  return useMemo(() => ({
    createNewWorkbook,
    exportXlsx,
    fileInputRef,
    handleFileInputChange,
    openFilePicker,
    saveCopy,
  }), [createNewWorkbook, exportXlsx, handleFileInputChange, openFilePicker, saveCopy]);
}
