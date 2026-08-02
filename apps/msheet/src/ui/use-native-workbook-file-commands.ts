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
  type NativeWorkbookFormatErrorCode,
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
  openFilePicker: () => void;
  saveCopy: () => void;
}

const OPEN_ERROR_KEYS = {
  "invalid-document": "file.openError.invalidDocument",
  "invalid-envelope": "file.openError.invalidEnvelope",
  "invalid-json": "file.openError.invalidJson",
  "unsupported-version": "file.openError.unsupportedVersion",
} as const satisfies Record<NativeWorkbookFormatErrorCode, UiMessageKey>;

function sanitizeDownloadFileName(name: string): string {
  const sanitized = name
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_")
    .trim()
    .replace(/\.+$/g, "");
  return sanitized || "Untitled spreadsheet";
}

function getDownloadFileName(): string {
  const identity = getWorkbookIdentity();
  const baseName = identity.name
    ?? identity.fileName?.replace(/\.msheet$/i, "")
    ?? "Untitled spreadsheet";
  return `${sanitizeDownloadFileName(baseName)}${NATIVE_WORKBOOK_EXTENSION}`;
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

export function useNativeWorkbookFileCommands(): NativeWorkbookFileCommands {
  const { t } = useUiStrings();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const openRequestIdRef = useRef(0);

  const handleFileInputChange = useCallback((event: ChangeEvent<HTMLInputElement>) => {
    const file = event.currentTarget.files?.[0] ?? null;
    event.currentTarget.value = "";
    if (!file) return;

    const requestId = ++openRequestIdRef.current;
    file.text()
      .then((text) => parseNativeWorkbook(text))
      .then(({ state }) => {
        if (requestId !== openRequestIdRef.current) return;
        replaceSpreadsheetStoreDocument(state);
        setOpenedWorkbookIdentity(file.name);
        publishUiFeedback({ code: "nativeOpened", detail: file.name });
      })
      .catch((error: unknown) => {
        if (requestId !== openRequestIdRef.current) return;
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
    const fileName = getDownloadFileName();
    downloadNativeWorkbook(fileName, exported.text);
    publishUiFeedback({ code: "nativeSaved", detail: fileName });
  }, []);

  return useMemo(() => ({
    createNewWorkbook,
    fileInputRef,
    handleFileInputChange,
    openFilePicker,
    saveCopy,
  }), [createNewWorkbook, handleFileInputChange, openFilePicker, saveCopy]);
}
