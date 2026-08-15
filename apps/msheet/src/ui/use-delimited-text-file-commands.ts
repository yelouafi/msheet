import {
  useCallback,
  useMemo,
  useRef,
  useState,
  type ChangeEvent,
  type RefObject,
} from "react";
import {
  DelimitedTextParseError,
  parseDelimitedText,
  type DelimitedTextDelimiter,
} from "./spreadsheet-ui-session";
import { useDelimitedTextActions } from "./use-delimited-text-model";
import { useUiStrings } from "./ui-i18n";
import { publishUiFeedback } from "../ui-feedback";

type DelimitedTextKind = "csv" | "tsv";

export interface DelimitedTextFileCommands {
  exportFile: (kind: DelimitedTextKind) => void;
  fileInputRef: RefObject<HTMLInputElement | null>;
  handleFileInputChange: (event: ChangeEvent<HTMLInputElement>) => void;
  importError: string | null;
  openFilePicker: () => void;
}

function getDelimitedTextKind(file: File): DelimitedTextKind {
  const lowerName = file.name.toLowerCase();
  if (lowerName.endsWith(".tsv") || file.type === "text/tab-separated-values") return "tsv";
  return "csv";
}

function getDelimiterForKind(kind: DelimitedTextKind): DelimitedTextDelimiter {
  return kind === "tsv" ? "\t" : ",";
}

function getImportedSheetName(fileName: string): string {
  const baseName = (fileName.split(/[\\/]/).pop() ?? fileName)
    .replace(/\.(csv|tsv)$/i, "")
    .trim();
  return baseName || "Imported";
}

function sanitizeDownloadFileName(name: string): string {
  const sanitized = name
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_")
    .trim();
  return sanitized || "Sheet";
}

function downloadDelimitedText(fileName: string, text: string, type: string): void {
  const url = URL.createObjectURL(new Blob([text], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.style.display = "none";
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

export function useDelimitedTextFileCommands(): DelimitedTextFileCommands {
  const { t } = useUiStrings();
  const actions = useDelimitedTextActions();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [importError, setImportError] = useState<string | null>(null);

  const importFile = useCallback(async (file: File) => {
    const kind = getDelimitedTextKind(file);
    const text = await file.text();
    const rows = parseDelimitedText(text, { delimiter: getDelimiterForKind(kind) });
    const result = actions.importRows(getImportedSheetName(file.name), rows);
    if (result.writeResult && !result.writeResult.ok) {
      throw new Error(result.writeResult.error.message);
    }
  }, [actions]);

  const handleFileInputChange = useCallback((event: ChangeEvent<HTMLInputElement>) => {
    const file = event.currentTarget.files?.[0] ?? null;
    event.currentTarget.value = "";
    if (!file) return;

    importFile(file)
      .then(() => {
        setImportError(null);
        publishUiFeedback({ code: "imported", detail: file.name });
      })
      .catch((error: unknown) => {
        setImportError(
          error instanceof DelimitedTextParseError
            ? t("toolbar.importDelimitedTextInvalid")
            : t("toolbar.importDelimitedTextError"),
        );
        publishUiFeedback({ code: "importFailed" });
      });
  }, [importFile, t]);

  const openFilePicker = useCallback(() => {
    fileInputRef.current?.click();
  }, []);

  const exportFile = useCallback((kind: DelimitedTextKind) => {
    const result = actions.exportActiveSheet(getDelimiterForKind(kind));
    downloadDelimitedText(
      `${sanitizeDownloadFileName(result.sheetName)}.${kind}`,
      result.text,
      kind === "csv"
        ? "text/csv;charset=utf-8"
        : "text/tab-separated-values;charset=utf-8",
    );
    setImportError(null);
    publishUiFeedback({ code: "exported", detail: result.sheetName });
  }, [actions]);

  return useMemo(() => ({
    exportFile,
    fileInputRef,
    handleFileInputChange,
    importError,
    openFilePicker,
  }), [exportFile, handleFileInputChange, importError, openFilePicker]);
}
